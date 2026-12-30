//! The operations change a workbook as the oracle changes it.

use sheetrs_testkit::ops;
use sheetrs_testkit::ops::apply;
use std::collections::BTreeMap;

use sheetrs_core::{
    Cell, CellPos, CellRef, ErrorKind, Formula, LineAttrs, LineVisibility, Value, Workbook,
};
use sheetrs_formula::{Context, Dialect, parse, parse_name, print, print_native};
use sheetrs_ops::{Clipboard, Error, Notes, Operation};
use sheetrs_testkit::case::{
    BackgroundState, Case, CellInput, CellValue, NamedRangeState, Observed, Op, Read, SheetSpec,
};
use sheetrs_testkit::oracle;

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn sheet(name: &str, cells: &[(&str, CellInput)]) -> SheetSpec {
    SheetSpec {
        name: name.to_owned(),
        cells: cells
            .iter()
            .map(|(address, content)| ((*address).to_owned(), content.clone()))
            .collect::<BTreeMap<_, _>>(),
    }
}

fn formula(text: &str) -> CellInput {
    CellInput::Text(text.to_owned())
}

/// The cell at an A1 address.
fn at(address: &str) -> Result<CellPos, Box<dyn std::error::Error>> {
    let reference = CellRef::from_a1(address)?;
    Ok(CellPos {
        row: reference.row.index,
        col: reference.col.index,
    })
}

/// The workbook of a case, with its formulas written for XLSX and calculated by the oracle's
/// numbers: the tests compare formulas and what the cells hold, not calculations.
fn workbook_of(
    case: &Case,
    values: &[(&str, &str, f64)],
) -> Result<Workbook, Box<dyn std::error::Error>> {
    workbook_with(case, values, &[], &[])
}

/// Like [`workbook_of`], with styles on cells, as (sheet, cell, style), and array formulas, as
/// (sheet, first cell, last cell, formula text).
fn workbook_with(
    case: &Case,
    values: &[(&str, &str, f64)],
    styles: &[(&str, &str, u32)],
    arrays: &[(&str, &str, &str, &str)],
) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    for spec in &case.sheets {
        let mut builder = workbook.sheet_builder(spec.name.clone());
        for (sheet, address, style) in styles {
            if *sheet == spec.name {
                builder.set_cell_style(at(address)?, *style);
            }
        }
        for (sheet, first, last, text) in arrays {
            if *sheet == spec.name {
                builder.fill_array(at(first)?, at(last)?, text)?;
            }
        }
        for (address, content) in &spec.cells {
            let pos = at(address)?;
            let cell = match content {
                CellInput::Number(number) => Cell {
                    value: Value::Number(*number),
                    formula: None,
                    stale: false,
                },
                CellInput::Text(text) => match text.strip_prefix('=') {
                    Some(body) => {
                        let value = values
                            .iter()
                            .find(|(sheet, cell, _)| *sheet == spec.name && cell == address)
                            .map_or(0.0, |(_, _, v)| *v);
                        Cell {
                            value: Value::Number(value),
                            formula: Some(Formula::Text(to_xlsx(body))),
                            stale: false,
                        }
                    }
                    None => Cell {
                        value: Value::Text(text.as_str().into()),
                        formula: None,
                        stale: false,
                    },
                },
            };
            builder.set(pos, &cell)?;
        }
        builder.finish();
    }
    Ok(workbook)
}

/// A formula of the UNO grammar as XLSX writes it.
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
            '$' if chars.peek() == Some(&'\'') => {
                // A name between quotes, with an apostrophe written twice.
                chars.next();
                let mut name = String::from("'");
                while let Some(next) = chars.next() {
                    name.push(next);
                    if next == '\'' && chars.next_if_eq(&'\'').is_none() {
                        break;
                    }
                    if next == '\'' {
                        name.push('\'');
                    }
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

/// What the cell at `pos` of `sheet` holds, as the oracle shows a cell.
fn shown(workbook: &Workbook, sheet: &str, pos: CellPos) -> CellValue {
    let Some(cell) = workbook
        .sheet(sheet)
        .and_then(|view| view.get(pos))
        .map(|view| view.to_cell())
    else {
        return CellValue::Empty;
    };
    let ods = workbook.formula_grammar() == sheetrs_core::FormulaGrammar::OpenFormula;
    let text = cell.formula.as_ref().and_then(|formula| match formula {
        Formula::Text(text) if ods => text
            .strip_prefix("of:=")
            .and_then(|body| parse(body, Dialect::OpenFormula, Context::default()).ok())
            .map(|expression| format!("={}", print_native(&expression))),
        Formula::Text(text) => parse(text, Dialect::Ooxml, Context::default())
            .ok()
            .map(|expression| format!("={}", print_native(&expression))),
        Formula::Shared { .. } => None,
    });
    match cell.value {
        Value::Number(v) => CellValue::Number { v, formula: text },
        Value::EmptyResult => CellValue::Number {
            v: 0.0,
            formula: text,
        },
        Value::Text(v) => CellValue::String {
            v: v.to_string(),
            formula: text,
        },
        Value::Error(kind) => CellValue::Error {
            code: 0,
            text: kind.as_text().to_owned(),
            formula: text,
        },
        _ => CellValue::Empty,
    }
}

/// Runs `case` in the oracle and `operations` in the model, and lists the cells of the reads
/// that differ.
fn differences(
    case: Case,
    operations: &[Operation],
    values: &[(&str, &str, f64)],
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    differences_with(case, |_| {}, operations, |_| {}, values)
}

/// Like [`differences`], with `setup` run on the workbook of the model before the operations.
fn differences_with(
    case: Case,
    setup: impl FnOnce(&mut Workbook),
    operations: &[Operation],
    after: impl FnOnce(&mut Workbook),
    values: &[(&str, &str, f64)],
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    Ok(compare(case, setup, operations, after, values, false)?.0)
}

/// What a comparison with the oracle found: the cells that differ, the names of the oracle and
/// the model after the operations.
type Comparison = (Vec<String>, Vec<NamedRangeState>, Workbook);

/// Runs `case` in the oracle and `operations` in the model, and lists the cells of the reads
/// that differ: the formula of each cell and, when `results` is set, also what a formula gives.
fn compare(
    case: Case,
    setup: impl FnOnce(&mut Workbook),
    operations: &[Operation],
    after: impl FnOnce(&mut Workbook),
    values: &[(&str, &str, f64)],
    results: bool,
) -> Result<Comparison, Box<dyn std::error::Error>> {
    let mut workbook = workbook_of(&case, values)?;
    setup(&mut workbook);
    for operation in operations {
        apply(&mut workbook, operation)?;
    }
    after(&mut workbook);
    let reads: Vec<(String, String)> = case
        .reads
        .iter()
        .map(|read| (read.sheet.clone(), read.range.clone()))
        .collect();
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    let mut found = Vec::new();
    for (read, (sheet_name, range)) in observed.reads.iter().zip(&reads) {
        let from = at(range
            .split_once(':')
            .map_or(range.as_str(), |(from, _)| from))?;
        for (row_offset, line) in read.cells.iter().enumerate() {
            for (col_offset, oracle_cell) in line.iter().enumerate() {
                let pos = CellPos {
                    row: from.row + u32::try_from(row_offset)?,
                    col: from.col + u32::try_from(col_offset)?,
                };
                let ours = shown(&workbook, sheet_name, pos);
                let same = match (formula_of(oracle_cell), formula_of(&ours)) {
                    (Some(a), Some(b)) => {
                        normalized(a) == normalized(b)
                            && (!results || values_match(oracle_cell, &ours))
                    }
                    (None, None) => values_match(oracle_cell, &ours),
                    _ => false,
                };
                if !same {
                    found.push(format!(
                        "{sheet_name}!{pos:?}: oracle {oracle_cell:?}, ours {ours:?}"
                    ));
                }
            }
        }
    }
    Ok((found, observed.named_ranges, workbook))
}

/// The formula that an observed cell shows.
fn formula_of(cell: &CellValue) -> Option<&String> {
    match cell {
        CellValue::Number { formula, .. }
        | CellValue::String { formula, .. }
        | CellValue::Error { formula, .. }
        | CellValue::NonFinite { formula, .. } => formula.as_ref(),
        CellValue::Empty => None,
    }
}

/// A formula in lower case with `,` between arguments as the model writes them, a reference that
/// was deleted written as `#ref!` alone, and a range whose two ends are the same cell of the same
/// sheet written as that cell.
fn normalized(text: &str) -> String {
    let lower = text.to_lowercase().replace(';', ",");
    let mut out = String::new();
    let mut rest = lower.as_str();
    while let Some(at) = rest.find("#ref!") {
        let before = &rest[..at];
        let kept =
            before.trim_end_matches(|c: char| c.is_alphanumeric() || matches!(c, '$' | '\'' | '.'));
        out.push_str(kept);
        out.push_str("#ref!");
        rest = &rest[at + "#ref!".len()..];
        // What the oracle writes after the error of a sheet that is gone: the cells it read.
        loop {
            let after = rest.trim_start_matches(|c: char| {
                c.is_alphanumeric() || matches!(c, '$' | '.' | ':' | '\'')
            });
            let after = after.strip_prefix("#ref!").unwrap_or(after);
            if after.len() == rest.len() {
                break;
            }
            rest = after;
        }
    }
    out.push_str(rest);
    drop_repeated_sheet(&collapse_equal_ends(&out))
}

/// `text` without the sheet of the second end of a range that names the sheet of the first again
/// (`$s1.a1:$s1.b2` is `$s1.a1:b2`): the oracle shows that sheet when the range was written with
/// it, and the model, which writes the formula in the grammar of XLSX, does not keep it.
fn drop_repeated_sheet(text: &str) -> String {
    let is_boundary = |c: char| matches!(c, '(' | ',' | '=' | '+' | '-' | '*' | '/' | ' ' | ')');
    let mut out = String::new();
    let mut rest = text;
    while let Some(colon) = rest.find(':') {
        let head = &rest[..colon];
        let start = head.rfind(is_boundary).map_or(0, |at| at + 1);
        let sheet = head[start..]
            .rfind('.')
            .map(|dot| &head[start..=start + dot]);
        out.push_str(&rest[..=colon]);
        rest = &rest[colon + 1..];
        if let Some(sheet) = sheet.filter(|sheet| sheet.starts_with('$')) {
            rest = rest.strip_prefix(sheet).unwrap_or(rest);
        }
    }
    out.push_str(rest);
    out
}

/// `text` with each `x:x` written as `x`, where `x` is a reference.
fn collapse_equal_ends(text: &str) -> String {
    let is_boundary = |c: char| matches!(c, '(' | ',' | '=' | '+' | '-' | '*' | '/' | ' ' | ')');
    let mut out = String::new();
    let mut rest = text;
    while let Some(colon) = rest.find(':') {
        let head = &rest[..colon];
        let start = head.rfind(is_boundary).map_or(0, |at| at + 1);
        let after = &rest[colon + 1..];
        let end = after.find(is_boundary).unwrap_or(after.len());
        if head[start..] == after[..end] && !after[..end].is_empty() {
            out.push_str(head);
            rest = &after[end..];
        } else {
            out.push_str(&rest[..=colon]);
            rest = after;
        }
    }
    out.push_str(rest);
    out
}

/// Whether two cells without formula hold the same.
fn values_match(a: &CellValue, b: &CellValue) -> bool {
    match (a, b) {
        (CellValue::Number { v: a, .. }, CellValue::Number { v: b, .. }) => {
            a.to_bits() == b.to_bits()
        }
        (CellValue::String { v: a, .. }, CellValue::String { v: b, .. })
        | (CellValue::Error { text: a, .. }, CellValue::Error { text: b, .. }) => a == b,
        (CellValue::Empty, CellValue::Empty) => true,
        _ => false,
    }
}

fn read(sheet: &str, range: &str) -> Read {
    Read {
        sheet: sheet.to_owned(),
        range: range.to_owned(),
    }
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn deleting_rows_moves_rewrites() -> TestResult {
    let case = Case {
        name: "delete_rows".to_owned(),
        sheets: vec![
            sheet(
                "S1",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("A2", CellInput::Number(2.0)),
                    ("A3", CellInput::Number(3.0)),
                    ("A4", CellInput::Number(4.0)),
                    ("B1", formula("=SUM(A1:A4)")),
                    ("B2", formula("=A2+A3")),
                    ("B4", formula("=A4*2")),
                    ("C1", formula("=$S2.A1+$S2.A2")),
                ],
            ),
            sheet(
                "S2",
                &[("A1", CellInput::Number(10.0)), ("A2", formula("=$S1.A3"))],
            ),
        ],
        ops: vec![Op::DeleteRows {
            sheet: "S1".to_owned(),
            rows: "2:3".to_owned(),
        }],
        reads: vec![read("S1", "A1:C3"), read("S2", "A1:A2")],
    };
    let found = differences(case, &[ops::delete_rows("S1", 1..3)], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn deleting_columns_moves_rewrites() -> TestResult {
    let case = Case {
        name: "delete_columns".to_owned(),
        sheets: vec![
            sheet(
                "S1",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("B1", CellInput::Number(2.0)),
                    ("C1", CellInput::Number(3.0)),
                    ("D1", CellInput::Number(4.0)),
                    ("A2", formula("=SUM(A1:D1)")),
                    ("B2", formula("=B1+C1")),
                    ("D2", formula("=D1*2")),
                    ("A3", formula("=$S2.B1")),
                ],
            ),
            sheet("S2", &[("B1", formula("=$S1.D1"))]),
        ],
        ops: vec![Op::DeleteColumns {
            sheet: "S1".to_owned(),
            columns: "B:C".to_owned(),
        }],
        reads: vec![read("S1", "A1:C3"), read("S2", "B1")],
    };
    let found = differences(case, &[ops::delete_columns("S1", 1..3)], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn deleted_columns_leave_ref_results() -> TestResult {
    let case = Case {
        name: "delete_columns_ref_results".to_owned(),
        sheets: vec![
            sheet(
                "S1",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("B1", CellInput::Number(2.0)),
                    ("C1", CellInput::Number(3.0)),
                    ("A2", formula("=B1+1")),
                    ("A3", formula("=SUM(B1:B2)")),
                    ("A4", formula("=IF(B1>0;1;2)")),
                    ("A5", formula("=A2*2")),
                    ("A6", formula("=A5&\"x\"")),
                    ("C2", formula("=C1+1")),
                ],
            ),
            sheet("S2", &[("A1", formula("=$S1.B1+1"))]),
        ],
        ops: vec![
            Op::DeleteColumns {
                sheet: "S1".to_owned(),
                columns: "B".to_owned(),
            },
            Op::Recalculate,
        ],
        reads: vec![read("S1", "A1:B6"), read("S2", "A1")],
    };
    let (found, _, _) = compare(
        case,
        |_| {},
        &[ops::delete_columns("S1", 1..2)],
        recalculated,
        &[
            ("S1", "A2", 3.0),
            ("S1", "A3", 2.0),
            ("S1", "A4", 1.0),
            ("S1", "A5", 6.0),
            ("S1", "C2", 4.0),
            ("S2", "A1", 3.0),
        ],
        true,
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn turning_formulas_into_values() -> TestResult {
    let case = Case {
        name: "to_values".to_owned(),
        sheets: vec![sheet(
            "S1",
            &[
                ("A1", CellInput::Number(1.0)),
                ("A2", CellInput::Number(2.0)),
                ("B1", formula("=A1+A2")),
                ("B2", formula("=B1*2")),
                ("C1", formula("=B1+1")),
            ],
        )],
        ops: vec![Op::ToValues {
            sheet: "S1".to_owned(),
            range: "B1:B2".to_owned(),
        }],
        reads: vec![read("S1", "A1:C2")],
    };
    let found = differences(
        case,
        &[ops::to_values("S1", at("B1")?, at("B2")?)],
        &[("S1", "B1", 3.0), ("S1", "B2", 6.0), ("S1", "C1", 4.0)],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// The rows of the sheet that the model hides, from zero.
fn hidden_in_model(workbook: &Workbook, sheet: &str) -> Vec<u32> {
    let Some(view) = workbook.sheet(sheet) else {
        return Vec::new();
    };
    let mut rows = Vec::new();
    for (first, last, attrs) in view.row_attrs() {
        if attrs.visibility.is_hidden() {
            rows.extend(first..=last);
        }
    }
    rows
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn hidden_rows_stay_hidden_follow_rows() -> TestResult {
    let cells: Vec<(String, CellInput)> = (1..=6)
        .map(|row| (format!("A{row}"), CellInput::Number(f64::from(row))))
        .collect();
    let spec = SheetSpec {
        name: "S1".to_owned(),
        cells: cells.into_iter().collect(),
    };
    let case = Case {
        name: "hide_rows".to_owned(),
        sheets: vec![spec],
        ops: vec![
            Op::HideRows {
                sheet: "S1".to_owned(),
                rows: "2:3".to_owned(),
            },
            Op::DeleteRows {
                sheet: "S1".to_owned(),
                rows: "1".to_owned(),
            },
            Op::HideRows {
                sheet: "S1".to_owned(),
                rows: "5".to_owned(),
            },
        ],
        reads: vec![read("S1", "A1:A39")],
    };
    let mut workbook = workbook_of(&case, &[])?;
    for operation in [
        ops::hide_rows("S1", 1..3),
        ops::delete_rows("S1", 0..1),
        ops::hide_rows("S1", 4..5),
    ] {
        apply(&mut workbook, &operation)?;
    }
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    assert_eq!(
        observed.sheets[0].hidden_rows,
        hidden_in_model(&workbook, "S1")
    );
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn clearing_range_empties_cells() -> TestResult {
    let case = Case {
        name: "clear".to_owned(),
        sheets: vec![sheet(
            "S1",
            &[
                ("A1", CellInput::Number(1.0)),
                ("A2", CellInput::Text("x".to_owned())),
                ("A3", formula("=A1*2")),
                ("B1", formula("=A1+1")),
                ("B2", formula("=COUNTA(A1:A3)")),
                ("C1", CellInput::Number(7.0)),
            ],
        )],
        ops: vec![
            Op::Clear {
                sheet: "S1".to_owned(),
                range: "A1:A39".to_owned(),
            },
            Op::Recalculate,
        ],
        reads: vec![read("S1", "A1:C3")],
    };
    let found = differences(
        case,
        &[Operation::Clear {
            target: sheetrs_ops::CellsRef {
                sheet: "S1".to_owned(),
                first: at("A1")?,
                last: at("A3")?,
            }
            .into(),
            notes: Notes::Keep,
        }],
        &[("S1", "A3", 2.0), ("S1", "B1", 2.0), ("S1", "B2", 3.0)],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn deleting_name_errors_users() -> TestResult {
    let sheets = || {
        vec![sheet(
            "S1",
            &[
                ("A1", CellInput::Number(1.0)),
                ("B1", formula("=G+1")),
                ("B2", formula("=SUM(G)")),
            ],
        )]
    };
    let name = |scope: Option<usize>| sheetrs_core::NamedExpression {
        name: "G".to_owned(),
        scope,
        expression: "S1!$A$1".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    };
    // A name of the workbook and the same name scoped to the sheet.
    for scope in [None, Some("S1")] {
        let case = Case {
            name: "delete_name".to_owned(),
            sheets: sheets(),
            ops: vec![
                Op::AddName {
                    name: "G".to_owned(),
                    expression: "$S1.$A$1".to_owned(),
                    sheet: scope.map(str::to_owned),
                },
                Op::DeleteName {
                    name: "G".to_owned(),
                    sheet: scope.map(str::to_owned),
                },
                Op::Recalculate,
            ],
            reads: vec![read("S1", "A1:B2")],
        };
        let found = differences_with(
            case,
            |workbook| {
                workbook.define_name(name(scope.map(|_| 0)));
            },
            &[Operation::delete_name(sheetrs_ops::NameRef {
                name: "G".to_owned(),
                sheet: scope.map(str::to_owned),
            })],
            |workbook| {
                let options = sheetrs_calc::Options {
                    now: sheetrs_calc::Clock::Fixed(45_000.0),
                    all: false,
                };
                sheetrs_calc::recalculate(workbook, options).expect("the formulas calculate");
            },
            &[("S1", "B1", 2.0), ("S1", "B2", 1.0)],
        )?;
        assert!(found.is_empty(), "{scope:?}\n{}", found.join("\n"));
    }
    Ok(())
}

/// Calculates the formulas that the model marks to calculate, as the tests after an operation do.
fn calculate(workbook: &mut Workbook) {
    let options = sheetrs_calc::Options {
        now: sheetrs_calc::Clock::Fixed(45_000.0),
        all: false,
    };
    sheetrs_calc::recalculate(workbook, options).expect("the formulas calculate");
}

/// A name of the workbook that the model holds and the oracle is given as `$S1.` ranges.
fn name_over(name: &str, expression: &str) -> sheetrs_core::NamedExpression {
    sheetrs_core::NamedExpression {
        name: name.to_owned(),
        scope: None,
        expression: expression.to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    }
}

/// A name's expression without quotes around sheets, in lower case.
fn plain(expression: &str) -> String {
    expression.replace('\'', "").to_lowercase()
}

/// Compares the cells, the results and the names of the model with the oracle's, and the
/// differences found.
fn insertion_differences(
    case: Case,
    operation: &Operation,
    values: &[(&str, &str, f64)],
    name: (&str, &str),
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let (found, names, workbook) = compare(
        case,
        |workbook| {
            workbook.define_name(name_over(name.0, name.1));
        },
        std::slice::from_ref(operation),
        calculated_all,
        values,
        true,
    )?;
    let mut found = found;
    let ours: Vec<String> = workbook
        .names()
        .iter()
        .map(|defined| plain(&defined.expression))
        .collect();
    let theirs: Vec<String> = names
        .iter()
        .map(|defined| plain(&to_xlsx(&defined.content.replace('\'', ""))))
        .collect();
    if ours != theirs {
        found.push(format!("names: oracle {theirs:?}, ours {ours:?}"));
    }
    Ok(found)
}

/// The cells of the rows tests: numbers in `A` and `B`, formulas in `D`, and a second sheet that
/// reads the first.
fn rows_case(ops: Vec<Op>) -> Case {
    Case {
        name: "add_rows".to_owned(),
        sheets: vec![
            sheet(
                "S1",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("A2", CellInput::Number(2.0)),
                    ("A3", CellInput::Number(3.0)),
                    ("A4", CellInput::Number(4.0)),
                    ("A5", CellInput::Number(5.0)),
                    ("B3", CellInput::Number(30.0)),
                    ("D1", formula("=SUM(A1:A5)")),
                    ("D2", formula("=A3")),
                    ("D3", formula("=$A$3")),
                    ("D4", formula("=SUM(A:A)")),
                    ("D5", formula("=SUM(3:3)")),
                    ("D6", formula("=SUM(A1:A2)")),
                    ("D7", formula("=SUM(A3:A5)")),
                    ("D8", formula("=OFFSET(A1;2;0)")),
                    ("D9", formula("=INDIRECT(\"A3\")")),
                    ("D10", formula("=$S2.A1")),
                    ("D11", formula("=SUM(NN)")),
                    ("D12", formula("=SUM(A1:A1048576)")),
                ],
            ),
            sheet(
                "S2",
                &[
                    ("A1", CellInput::Number(7.0)),
                    ("A2", formula("=SUM($S1.A1:A5)")),
                    ("A3", formula("=$S1.A3")),
                    ("A4", formula("=SUM($S1.A:A)")),
                    ("A5", formula("=A1")),
                ],
            ),
        ],
        ops,
        reads: vec![read("S1", "A1:D13"), read("S2", "A1:A5")],
    }
}

const ROWS_VALUES: &[(&str, &str, f64)] = &[
    ("S1", "D1", 15.0),
    ("S1", "D2", 3.0),
    ("S1", "D3", 3.0),
    ("S1", "D4", 15.0),
    ("S1", "D5", 36.0),
    ("S1", "D6", 3.0),
    ("S1", "D7", 12.0),
    ("S1", "D8", 3.0),
    ("S1", "D9", 3.0),
    ("S1", "D10", 7.0),
    ("S1", "D11", 9.0),
    ("S1", "D12", 15.0),
    ("S2", "A2", 15.0),
    ("S2", "A3", 3.0),
    ("S2", "A4", 15.0),
    ("S2", "A5", 7.0),
];

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn adding_rows_rewrites_formulas_names() -> TestResult {
    for (span, first, count) in [("3", 2, 1), ("3:4", 2, 2), ("1", 0, 1), ("6", 5, 1)] {
        let case = rows_case(vec![
            Op::AddName {
                name: "NN".to_owned(),
                expression: "$S1.$A$2:$A$4".to_owned(),
                sheet: None,
            },
            Op::AddRows {
                sheet: "S1".to_owned(),
                rows: span.to_owned(),
            },
            Op::RecalculateHard,
        ]);
        let found = insertion_differences(
            case,
            &ops::insert_rows("S1", first..first + count),
            ROWS_VALUES,
            ("NN", "S1!$A$2:$A$4"),
        )?;
        assert!(found.is_empty(), "rows {span}\n{}", found.join("\n"));
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn adding_rows_pushes_the_cells_that_are_read_out_of_the_sheet() -> TestResult {
    let mut all = Vec::new();
    for (span, first, count) in [("5", 4, 1), ("5:7", 4, 3), ("1048570", 1_048_569, 1)] {
        let case = Case {
            name: "add_rows_past_the_end".to_owned(),
            sheets: vec![sheet(
                "S1",
                &[
                    ("A1", formula("=A1048576")),
                    ("A2", formula("=SUM(A1048570:A1048576)")),
                    ("A3", formula("=SUM(A1048575:A1048576)")),
                    ("B3", formula("=SUM(A1048576:C1048576)")),
                    ("C1", CellInput::Number(1.0)),
                ],
            )],
            ops: vec![
                Op::AddRows {
                    sheet: "S1".to_owned(),
                    rows: span.to_owned(),
                },
                Op::RecalculateHard,
            ],
            reads: vec![read("S1", "A1:D6")],
        };
        let found = differences(case, &[ops::insert_rows("S1", first..first + count)], &[])?;
        all.extend(found.iter().map(|line| format!("rows {span}: {line}")));
    }
    assert!(all.is_empty(), "\n{}", all.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn adding_columns_rewrites_formulas_names() -> TestResult {
    let case = |span: &str| Case {
        name: "add_columns".to_owned(),
        sheets: vec![
            sheet(
                "S1",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("B1", CellInput::Number(2.0)),
                    ("C1", CellInput::Number(3.0)),
                    ("D1", CellInput::Number(4.0)),
                    ("E1", CellInput::Number(5.0)),
                    ("A5", formula("=SUM(A1:E1)")),
                    ("B5", formula("=C1")),
                    ("C5", formula("=$C$1")),
                    ("D5", formula("=SUM(B:C)")),
                    ("E5", formula("=SUM(1:1)")),
                    ("F5", formula("=SUM(A1:B1)")),
                    ("G5", formula("=SUM(B1:C1)")),
                    ("H5", formula("=SUM(NN)")),
                    ("I5", formula("=$S2.A1")),
                ],
            ),
            sheet(
                "S2",
                &[
                    ("A1", CellInput::Number(7.0)),
                    ("B1", formula("=SUM($S1.A1:E1)")),
                    ("C1", formula("=$S1.C1")),
                    ("D1", formula("=SUM($S1.A:A)")),
                ],
            ),
        ],
        ops: vec![
            Op::AddName {
                name: "NN".to_owned(),
                expression: "$S1.$A$1:$C$1".to_owned(),
                sheet: None,
            },
            Op::AddColumns {
                sheet: "S1".to_owned(),
                columns: span.to_owned(),
            },
            Op::RecalculateHard,
        ],
        reads: vec![read("S1", "A1:L5"), read("S2", "A1:D1")],
    };
    let values = [
        ("S1", "A5", 15.0),
        ("S1", "B5", 3.0),
        ("S1", "C5", 3.0),
        ("S1", "D5", 11.0),
        ("S1", "E5", 15.0),
        ("S1", "F5", 3.0),
        ("S1", "G5", 5.0),
        ("S1", "H5", 6.0),
        ("S1", "I5", 7.0),
        ("S2", "B1", 15.0),
        ("S2", "C1", 3.0),
        ("S2", "D1", 15.0),
    ];
    for (span, first, count) in [("C", 2, 1), ("C:D", 2, 2), ("A", 0, 1), ("F", 5, 1)] {
        let found = insertion_differences(
            case(span),
            &ops::insert_columns("S1", first..first + count),
            &values,
            ("NN", "S1!$A$1:$C$1"),
        )?;
        assert!(found.is_empty(), "columns {span}\n{}", found.join("\n"));
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn new_row_takes_displaced_visibility() -> TestResult {
    let cells: Vec<(String, CellInput)> = (1..=6)
        .map(|row| (format!("A{row}"), CellInput::Number(f64::from(row))))
        .collect();
    for (span, first) in [("3", 2), ("4", 3), ("2", 1)] {
        let case = Case {
            name: "add_rows_hidden".to_owned(),
            sheets: vec![SheetSpec {
                name: "S1".to_owned(),
                cells: cells.clone().into_iter().collect(),
            }],
            ops: vec![
                Op::HideRows {
                    sheet: "S1".to_owned(),
                    rows: "2:3".to_owned(),
                },
                Op::AddRows {
                    sheet: "S1".to_owned(),
                    rows: span.to_owned(),
                },
            ],
            reads: vec![read("S1", "A1:A8")],
        };
        let mut workbook = workbook_of(&case, &[])?;
        for operation in [
            ops::hide_rows("S1", 1..3),
            ops::insert_rows("S1", first..first + 1),
        ] {
            apply(&mut workbook, &operation)?;
        }
        let observed = oracle::run(&[case])?.into_observed()?.remove(0);
        assert_eq!(
            observed.sheets[0].hidden_rows,
            hidden_in_model(&workbook, "S1"),
            "rows {span}"
        );
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn sheet_range_grows_inner_rows() -> TestResult {
    let numbers = |name: &str| {
        let cells: Vec<(String, CellInput)> = (1..=5)
            .map(|row| (format!("A{row}"), CellInput::Number(f64::from(row))))
            .collect();
        SheetSpec {
            name: name.to_owned(),
            cells: cells.into_iter().collect(),
        }
    };
    for (target, first, rows) in [("S2", 1, "2"), ("S1", 1, "2"), ("S3", 1, "2")] {
        let case = Case {
            name: "add_rows_3d".to_owned(),
            sheets: vec![
                numbers("S1"),
                numbers("S2"),
                numbers("S3"),
                sheet(
                    "S4",
                    &[
                        ("A1", formula("=SUM($S1.A1:$S3.A5)")),
                        ("A2", formula("=SUM($S1.A1:$S3.A3)")),
                    ],
                ),
            ],
            ops: vec![
                Op::AddRows {
                    sheet: target.to_owned(),
                    rows: rows.to_owned(),
                },
                Op::RecalculateHard,
            ],
            reads: vec![read("S4", "A1:A2")],
        };
        let found = differences_with(
            case,
            |workbook| {
                for (row, text) in [(0, "SUM(S1:S3!A1:A5)"), (1, "SUM(S1:S3!A1:A3)")] {
                    workbook
                        .set_formula_text(3, CellPos { row, col: 0 }, text, false)
                        .expect("the sheet is there");
                }
            },
            &[ops::insert_rows(target, first..first + 1)],
            calculate,
            &[("S4", "A1", 45.0), ("S4", "A2", 18.0)],
        )?;
        assert!(found.is_empty(), "rows in {target}\n{}", found.join("\n"));
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn adding_name_values_users() -> TestResult {
    for scope in [None, Some("S1")] {
        let case = Case {
            name: "add_name".to_owned(),
            sheets: vec![sheet(
                "S1",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("B1", formula("=G+1")),
                    ("B2", formula("=SUM(G)")),
                ],
            )],
            ops: vec![
                Op::AddName {
                    name: "G".to_owned(),
                    expression: "$S1.$A$1".to_owned(),
                    sheet: scope.map(str::to_owned),
                },
                Op::Recalculate,
            ],
            reads: vec![read("S1", "A1:B2")],
        };
        let found = differences_with(
            case,
            |_| {},
            &[Operation::AddName {
                target: sheetrs_ops::NameRef {
                    name: "G".to_owned(),
                    sheet: scope.map(str::to_owned),
                },
                expression: "S1!$A$1".to_owned(),
            }],
            |workbook| {
                let options = sheetrs_calc::Options {
                    now: sheetrs_calc::Clock::Fixed(45_000.0),
                    all: false,
                };
                sheetrs_calc::recalculate(workbook, options).expect("the formulas calculate");
            },
            &[],
        )?;
        assert!(found.is_empty(), "{scope:?}\n{}", found.join("\n"));
    }
    Ok(())
}

/// Names that the oracle refuses or accepts for a name of the workbook that already has `Dup`.
const NAMES_TO_DEFINE: &[&str] = &[
    "dup",
    "1abc",
    "?abc",
    "?",
    "a b",
    "a.b",
    "a-b",
    "\\abc",
    "a!b",
    "a€",
    "a\u{301}",
    "_",
    "_1",
    "a?b",
    "ñ",
    "é1",
    "٣abc",
    "²a",
    "TRUE",
    "A1",
    "A01",
    "Ab1",
    "XFD1",
    "XFE1",
    "A1048576",
    "A1048577",
    "A1x",
    "A1B2",
    "R",
    "C",
    "RC",
    "rc",
    "Rc",
    "R1",
    "C1",
    "R1C1",
    "r1c1",
    "RC1",
    "R1C",
    "R1x",
    "R1Cx",
    "RC1x",
    "C2abc",
    "R1C2x",
    "C1R1",
    "R1R",
    "R01x",
    "R1048576x",
    "C16384x",
    "RCx",
    "CR",
    "cR1x",
    "Rab",
    "R_1",
    "R0",
    "C0x",
    "R1C0x",
    "R0C1",
    "RC0x",
    "C16385x",
    "R1048577",
    "R1C16385",
];

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn name_refusals_match_oracle() -> TestResult {
    let long = ["x".repeat(255), "y".repeat(256), "z".repeat(300)];
    let names: Vec<&str> = NAMES_TO_DEFINE
        .iter()
        .copied()
        .chain(long.iter().map(String::as_str))
        .collect();
    let cases: Vec<Case> = names
        .iter()
        .map(|name| Case {
            name: (*name).to_owned(),
            sheets: vec![sheet("S1", &[("A1", CellInput::Number(1.0))])],
            ops: vec![add_name("Dup", "1", None), add_name(name, "1", None)],
            reads: vec![],
        })
        .collect();
    let report = oracle::run(&cases)?;
    let mut found = Vec::new();
    for (name, outcome) in names.iter().zip(report.results) {
        let refused_by_oracle = matches!(outcome, oracle::Outcome::Failed { .. });
        let mut workbook = Workbook::new();
        workbook.sheet_builder("S1").finish();
        let define = |name: &str| Operation::AddName {
            target: sheetrs_ops::NameRef {
                name: name.to_owned(),
                sheet: None,
            },
            expression: "1".to_owned(),
        };
        apply(&mut workbook, &define("Dup"))?;
        let ours = apply(&mut workbook, &define(name));
        if refused_by_oracle != ours.is_err() {
            found.push(format!(
                "{name:?}: oracle refused {refused_by_oracle}, model {ours:?}"
            ));
        }
    }
    assert!(found.is_empty(), "{}", found.join("\n"));
    Ok(())
}

fn replace_case(values: bool) -> Case {
    Case {
        name: "find_replace".to_owned(),
        sheets: vec![sheet(
            "S1",
            &[
                ("A1", CellInput::Text("foo".to_owned())),
                ("A2", CellInput::Text("Foobar foo".to_owned())),
                ("A3", CellInput::Number(12.0)),
                ("A4", CellInput::Text("7".to_owned())),
                ("B1", formula("=\"foo\"&\"bar\"")),
                ("B2", formula("=A3*10")),
                ("B3", formula("=A3&\"x\"")),
            ],
        )],
        ops: vec![
            Op::FindReplace {
                sheet: "S1".to_owned(),
                range: "A1:B4".to_owned(),
                search: if values { "foo" } else { "1" }.to_owned(),
                replace: if values { "zap" } else { "9" }.to_owned(),
                case_sensitive: false,
                whole_cell: false,
                values,
                options: sheetrs_testkit::case::SearchOptions::default(),
            },
            Op::Recalculate,
        ],
        reads: vec![read("S1", "A1:B4")],
    }
}

fn replace_in_model(search: &str, replacement: &str, mode: sheetrs_ops::SearchIn) -> Operation {
    Operation::FindReplace {
        within: sheetrs_ops::CellsRef {
            sheet: "S1".to_owned(),
            first: CellPos { row: 0, col: 0 },
            last: CellPos { row: 3, col: 1 },
        }
        .into(),
        search: sheetrs_ops::Search {
            text: search.to_owned(),
            matching: sheetrs_ops::Matching::Contains,
            case_sensitive: false,
            by_row: false,
            syntax: sheetrs_ops::Syntax::Text,
            look_in: mode,
            filtered_rows: false,
        },
        replacement: replacement.to_owned(),
    }
}

fn recalculated(workbook: &mut Workbook) {
    let options = sheetrs_calc::Options {
        now: sheetrs_calc::Clock::Fixed(45_000.0),
        all: false,
    };
    sheetrs_calc::recalculate(workbook, options).expect("the formulas calculate");
}

/// Calculates every formula, as the oracle has done when the operations start.
fn calculated_all(workbook: &mut Workbook) {
    let options = sheetrs_calc::Options {
        now: sheetrs_calc::Clock::Fixed(45_000.0),
        all: true,
    };
    sheetrs_calc::recalculate(workbook, options).expect("the formulas calculate");
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn replacing_formulas_rewrites_text() -> TestResult {
    let found = differences_with(
        replace_case(false),
        |_| {},
        &[replace_in_model("1", "9", sheetrs_ops::SearchIn::Formulas)],
        recalculated,
        &[("S1", "B1", 0.0), ("S1", "B2", 120.0), ("S1", "B3", 0.0)],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn replacing_values_makes_constants() -> TestResult {
    let found = differences_with(
        replace_case(true),
        calculated_all,
        &[replace_in_model(
            "foo",
            "zap",
            sheetrs_ops::SearchIn::Values,
        )],
        recalculated,
        &[("S1", "B1", 0.0), ("S1", "B2", 120.0), ("S1", "B3", 0.0)],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// A replacement of values that the order of the visit decides: `A2` reads `B1`, which a search by columns reaches
/// after `A2` and a search by rows before it. The oracle replaces by columns whatever the search says.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_replacement_visits_by_columns_whatever_the_search_says() -> TestResult {
    for by_row in [false, true] {
        let case = Case {
            name: "replace_by_row".to_owned(),
            sheets: vec![sheet(
                "S1",
                &[
                    ("B1", CellInput::Text("foo".to_owned())),
                    ("A2", formula("=B1")),
                ],
            )],
            ops: vec![
                Op::FindReplace {
                    sheet: "S1".to_owned(),
                    range: "A1:B2".to_owned(),
                    search: "foo".to_owned(),
                    replace: "zap".to_owned(),
                    case_sensitive: false,
                    whole_cell: false,
                    values: true,
                    options: sheetrs_testkit::case::SearchOptions {
                        by_row,
                        ..sheetrs_testkit::case::SearchOptions::default()
                    },
                },
                Op::Recalculate,
            ],
            reads: vec![read("S1", "A1:B2")],
        };
        let mut model = replace_in_model("foo", "zap", sheetrs_ops::SearchIn::Values);
        if let Operation::FindReplace { within, search, .. } = &mut model {
            *within = sheetrs_ops::CellsRef {
                sheet: "S1".to_owned(),
                first: CellPos { row: 0, col: 0 },
                last: CellPos { row: 1, col: 1 },
            }
            .into();
            search.by_row = by_row;
        }
        let found = differences_with(case, calculated_all, &[model], recalculated, &[])?;
        assert!(found.is_empty(), "by_row {by_row}\n{}", found.join("\n"));
    }
    Ok(())
}

/// The cells of a column with the number formats they have in the oracle: what a number, a
/// percentage, a date and a time show is not what a search looks at.
const EDIT_LINE_CELLS: &[(&str, f64, &str)] = &[
    ("A1", 1.0, "General"),
    ("A2", 1.0, "0.00"),
    ("A3", 1.0, "0%"),
    ("A4", 0.5, "0%"),
    ("A5", 0.125, "0.00%"),
    ("A8", 45_000.0, "YYYY-MM-DD"),
    ("A9", 45_000.5, "YYYY-MM-DD"),
    ("A10", 45_000.0, "DD/MM/YYYY"),
    ("A11", 0.25, "HH:MM:SS"),
    ("A12", 0.75, "H:MM"),
    ("A13", 0.5, "HH:MM:SS AM/PM"),
    ("A14", 1.25, "[HH]:MM:SS"),
    ("A15", 45_000.5, "DD/MM/YYYY HH:MM"),
    ("A16", 45_000.0, "DD/MM/YYYY HH:MM"),
    ("A17", 1e-10, "General"),
    ("A18", 1e-20, "General"),
    ("A19", 1e15, "General"),
    ("A20", 1e16, "General"),
    ("A21", 0.1 + 0.2, "General"),
    ("A22", 1234.5, "#,##0.00"),
    ("A23", 1.0 / 3.0, "0.00"),
    ("A24", 45_000.0, "MMMM D, YYYY"),
    ("A25", 1.0, "\"x\"0"),
    ("A26", 0.5, "HH:MM:SS"),
    ("A27", 45_000.25, "HH:MM:SS"),
    ("A28", 45_000.0, "D-M-YYYY"),
    ("A29", -1.5, "0.0;(0.0)"),
    ("A30", 0.0, "0;-0;\"zero\""),
    ("A31", -0.5, "0.0;0%"),
    ("A32", -0.5, "0%;0.0"),
    ("A33", -1.5, "[HH]:MM:SS"),
    ("A34", -1365.25, "[HH]:MM:SS"),
    ("A35", -1365.5, "[HH]:MM:SS"),
    ("A36", -32_767.0 / 24.0, "[HH]:MM:SS"),
    ("A37", 32_766.5 / 24.0, "[HH]:MM:SS"),
    ("A38", 32_767.0 / 24.0, "[HH]:MM:SS"),
    ("A39", 1365.5, "[HH]:MM:SS"),
    ("A40", -0.25, "HH:MM:SS"),
    ("A41", 1.5, "HH:MM:SS"),
    ("A42", 0.3, "[HH]:MM:SS"),
    ("A43", 45_000.0 + 1.999 / 86_400.0, "YYYY-MM-DD"),
    ("A44", 12_000_000.0, "YYYY-MM-DD"),
];

/// The whole texts searched for in the cells of [`EDIT_LINE_CELLS`].
const EDIT_LINE_SEARCHES: &[&str] = &[
    "1",
    "1.00",
    "100%",
    "50%",
    "12.5%",
    "2023-03-15",
    "2023-03-15 12:00:00",
    "03/15/2023",
    "03/15/2023 12:00:00",
    "03/15/2023 00:00:00",
    "12/30/1899",
    "06:00:00 AM",
    "06:00:00 PM",
    "12:00:00 PM",
    "12:00:00",
    "30:00:00",
    "0.0000000001",
    "1E-020",
    "1000000000000000",
    "1E+016",
    "0.3",
    "1234.5",
    "0.333333333333333",
    "x1",
    "100.00%",
    "15/03/2023",
    "March 15, 2023",
    "-1.5",
    "0",
    "zero",
    "-0.5",
    "-50%",
    "-36:00:00",
    "12/28/1899 12:00:00",
    "-32766:00:00",
    "04/03/1896 18:00:00",
    "-32772:00:00",
    "04/03/1896 12:00:00",
    "-32767:00:00",
    "04/03/1896 17:00:00",
    "32766:30:00",
    "09/26/1903 06:30:00",
    "32767:00:00",
    "09/26/1903 07:00:00",
    "32772:00:00",
    "09/26/1903 12:00:00",
    "-06:00:00",
    "36:00:00",
    "07:12:00",
    "2023-03-15 00:00:01",
    "12000000",
];

/// The model of the cells of [`EDIT_LINE_CELLS`], with the number formats the oracle was given, and
/// the texts of `cells` besides.
fn edit_line_workbook(cells: &[(&str, CellInput)]) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let styles: Vec<(&str, u32)> = EDIT_LINE_CELLS
        .iter()
        .map(|(address, _, format)| (*address, workbook.style_for_format(format)))
        .collect();
    let mut builder = workbook.sheet_builder("S1");
    for (address, style) in &styles {
        builder.set_cell_style(at(address)?, *style);
    }
    for (address, content) in cells {
        let value = match content {
            CellInput::Number(number) => Value::Number(*number),
            CellInput::Text(text) => Value::Text(text.as_str().into()),
        };
        builder.set(
            at(address)?,
            &Cell {
                value,
                formula: None,
                stale: false,
            },
        )?;
    }
    builder.finish();
    Ok(workbook)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn searching_values_looks_at_the_edit_line() -> TestResult {
    let mut cells: Vec<(&str, CellInput)> = EDIT_LINE_CELLS
        .iter()
        .map(|(address, value, _)| (*address, CellInput::Number(*value)))
        .collect();
    cells.push(("A6", CellInput::Text("1".to_owned())));
    cells.push(("A7", CellInput::Text("1.00".to_owned())));
    let searches = EDIT_LINE_SEARCHES;
    let case = |search: &str| Case {
        name: format!("edit_line_{search}"),
        sheets: vec![sheet("S1", &cells)],
        ops: EDIT_LINE_CELLS
            .iter()
            .map(|(address, _, format)| Op::SetNumberFormat {
                sheet: "S1".to_owned(),
                range: (*address).to_owned(),
                format: (*format).to_owned(),
            })
            .chain([Op::FindReplace {
                sheet: "S1".to_owned(),
                range: "A1:A44".to_owned(),
                search: search.to_owned(),
                replace: "hit".to_owned(),
                case_sensitive: false,
                whole_cell: true,
                values: true,
                options: sheetrs_testkit::case::SearchOptions::default(),
            }])
            .collect(),
        reads: vec![read("S1", "A1:A44")],
    };
    let cases: Vec<Case> = searches.iter().map(|search| case(search)).collect();
    let observed = oracle::run(&cases)?.into_observed()?;
    let mut found = Vec::new();
    for (search, observed) in searches.iter().zip(&observed) {
        let mut workbook = edit_line_workbook(&cells)?;
        apply(
            &mut workbook,
            &Operation::FindReplace {
                within: sheetrs_ops::CellsRef {
                    sheet: "S1".to_owned(),
                    first: CellPos { row: 0, col: 0 },
                    last: CellPos { row: 43, col: 0 },
                }
                .into(),
                search: sheetrs_ops::Search {
                    text: (*search).to_owned(),
                    matching: sheetrs_ops::Matching::Whole,
                    case_sensitive: false,
                    by_row: false,
                    syntax: sheetrs_ops::Syntax::Text,
                    look_in: sheetrs_ops::SearchIn::Values,
                    filtered_rows: false,
                },
                replacement: "hit".to_owned(),
            },
        )?;
        for (row, line) in observed.reads[0].cells.iter().enumerate() {
            let pos = CellPos {
                row: u32::try_from(row)?,
                col: 0,
            };
            let ours = shown(&workbook, "S1", pos);
            let oracle_hit = matches!(&line[0], CellValue::String { v, .. } if v == "hit");
            let our_hit = matches!(&ours, CellValue::String { v, .. } if v == "hit");
            if oracle_hit != our_hit {
                found.push(format!(
                    "search {search:?}, A{}: oracle {oracle_hit}, ours {our_hit}",
                    row + 1
                ));
            }
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn showing_rows_undoes_hiding_them() -> TestResult {
    let cells: Vec<(String, CellInput)> = (1..=5)
        .map(|row| (format!("A{row}"), CellInput::Number(f64::from(row))))
        .collect();
    let case = Case {
        name: "show_rows".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells: cells.into_iter().collect(),
        }],
        ops: vec![
            Op::HideRows {
                sheet: "S1".to_owned(),
                rows: "2:4".to_owned(),
            },
            Op::ShowRows {
                sheet: "S1".to_owned(),
                rows: "3".to_owned(),
            },
        ],
        reads: vec![read("S1", "A1:A5")],
    };
    let mut workbook = workbook_of(&case, &[])?;
    for operation in [
        ops::hide_rows("S1", 1..4),
        ops::show_rows("S1", [2..3, 4..5]),
    ] {
        apply(&mut workbook, &operation)?;
    }
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    assert_eq!(
        observed.sheets[0].hidden_rows,
        hidden_in_model(&workbook, "S1")
    );
    assert_eq!(hidden_in_model(&workbook, "S1"), [1, 3]);
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn hiding_sheet_keeps_last_shown() -> TestResult {
    let sheets = || vec![sheet("S1", &[]), sheet("S2", &[])];
    let hide = |name: &str| Op::HideSheet {
        sheet: name.to_owned(),
    };
    let show = |name: &str| Op::ShowSheet {
        sheet: name.to_owned(),
    };
    for (ops, model) in [
        (
            vec![hide("S1"), hide("S2")],
            vec![Operation::hide_sheet("S1"), Operation::hide_sheet("S2")],
        ),
        (
            vec![hide("S1"), show("S1")],
            vec![Operation::hide_sheet("S1"), Operation::show_sheet("S1")],
        ),
    ] {
        let case = Case {
            name: "hide_sheet".to_owned(),
            sheets: sheets(),
            ops,
            reads: vec![],
        };
        let mut workbook = workbook_of(&case, &[])?;
        for operation in &model {
            apply(&mut workbook, operation)?;
        }
        let observed = oracle::run(&[case])?.into_observed()?.remove(0);
        let ours: Vec<bool> = workbook
            .sheets()
            .map(|view| view.visibility() == sheetrs_core::Visibility::Visible)
            .collect();
        let theirs: Vec<bool> = observed.sheets.iter().map(|state| state.visible).collect();
        assert_eq!(ours, theirs);
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_very_hidden_sheet_is_shown_and_copied_as_the_office_does() -> TestResult {
    let mut all = Vec::new();
    for (label, ops, operations) in [
        (
            "show_it",
            vec![Op::ShowSheet {
                sheet: "S2".to_owned(),
            }],
            vec![Operation::show_sheet("S2")],
        ),
        (
            "hide_a_shown_sheet",
            vec![Op::HideSheet {
                sheet: "S1".to_owned(),
            }],
            vec![Operation::hide_sheet("S1")],
        ),
        (
            "copy_it",
            vec![Op::DuplicateSheet {
                sheet: "S2".to_owned(),
                name: Some("C".to_owned()),
                position: 3,
            }],
            vec![Operation::DuplicateSheet {
                sheet: "S2".to_owned(),
                name: Some("C".to_owned()),
                position: 3,
            }],
        ),
    ] {
        let case = Case {
            name: format!("very_hidden_{label}"),
            sheets: vec![sheet("S1", &[]), sheet("S2", &[]), sheet("S3", &[])],
            ops: Vec::new(),
            reads: Vec::new(),
        };
        let mut workbook = workbook_of(&case, &[])?;
        workbook.set_sheet_visibility(1, sheetrs_core::Visibility::VeryHidden)?;
        let path = format!("{}/very_hidden_{label}.xlsx", env!("CARGO_TARGET_TMPDIR"));
        let mut bytes = std::io::Cursor::new(Vec::new());
        sheetrs_xlsx::write(&workbook, &mut bytes)?;
        std::fs::write(&path, bytes.get_ref())?;
        let mut all_ops = vec![Op::Open { path, filter: None }];
        all_ops.extend(ops);
        let opened = Case {
            name: format!("very_hidden_{label}"),
            sheets: vec![sheet("Dummy", &[])],
            ops: all_ops,
            reads: Vec::new(),
        };
        let observed = oracle::run(&[opened])?.into_observed()?.remove(0);
        bytes.set_position(0);
        let mut model = sheetrs_xlsx::read(bytes)?;
        for operation in &operations {
            apply(&mut model, operation)?;
        }
        let ours: Vec<(String, bool)> = model
            .sheets()
            .map(|view| {
                (
                    view.name().to_owned(),
                    view.visibility() == sheetrs_core::Visibility::Visible,
                )
            })
            .collect();
        let theirs: Vec<(String, bool)> = observed
            .sheets
            .iter()
            .map(|state| (state.name.clone(), state.visible))
            .collect();
        if ours != theirs {
            all.push(format!("{label}: oracle {theirs:?}, ours {ours:?}"));
        }
    }
    assert!(all.is_empty(), "\n{}", all.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn sheets_added_moved_positions() -> TestResult {
    let case = Case {
        name: "sheet_order".to_owned(),
        sheets: vec![sheet("A", &[]), sheet("B", &[]), sheet("C", &[])],
        ops: vec![
            Op::AddSheet {
                name: "X".to_owned(),
                position: 1,
            },
            Op::AddSheet {
                name: "Y".to_owned(),
                position: 99,
            },
            Op::MoveSheet {
                sheet: "A".to_owned(),
                position: 2,
            },
            Op::MoveSheet {
                sheet: "Y".to_owned(),
                position: 0,
            },
        ],
        reads: vec![],
    };
    let mut workbook = workbook_of(&case, &[])?;
    for operation in [
        Operation::AddSheet {
            name: "X".to_owned(),
            position: 1,
        },
        Operation::AddSheet {
            name: "Y".to_owned(),
            position: 99,
        },
        Operation::MoveSheet {
            sheet: "A".to_owned(),
            position: 2,
        },
        Operation::MoveSheet {
            sheet: "Y".to_owned(),
            position: 0,
        },
    ] {
        apply(&mut workbook, &operation)?;
    }
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    let theirs: Vec<String> = observed
        .sheets
        .iter()
        .map(|state| state.name.clone())
        .collect();
    let ours: Vec<String> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    assert_eq!(ours, theirs);
    Ok(())
}

/// The names of the model as the oracle lists them: scope sheet, name and expression without
/// quotes, sorted.
fn names_of_model(workbook: &Workbook) -> Vec<(String, String, String)> {
    let sheets: Vec<String> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    let mut found: Vec<(String, String, String)> = workbook
        .names()
        .iter()
        .map(|name| {
            (
                name.scope.map_or_default(|scope| sheets[scope].clone()),
                name.name.clone(),
                plain(&xlsx_name_expression(workbook, &name.expression)),
            )
        })
        .collect();
    found.sort();
    found
}

/// The expression of a name of `workbook` in the grammar of XLSX, whatever the grammar of the
/// workbook.
fn xlsx_name_expression(workbook: &Workbook, expression: &str) -> String {
    if workbook.formula_grammar() != sheetrs_core::FormulaGrammar::OpenFormula {
        return expression.to_owned();
    }
    parse_name(expression, Dialect::OpenFormula, Context::default()).map_or_else(
        |_| expression.to_owned(),
        |parsed| print(&parsed, Dialect::Ooxml),
    )
}

/// The names of the oracle in the same shape as [`names_of_model`].
fn names_of_oracle(names: &[NamedRangeState]) -> Vec<(String, String, String)> {
    let mut found: Vec<(String, String, String)> = names
        .iter()
        .map(|name| {
            (
                name.scope.clone().unwrap_or_default(),
                name.name.clone(),
                plain(&to_xlsx(&name.content.replace('\'', ""))),
            )
        })
        .collect();
    found.sort();
    found
}

fn define(workbook: &mut Workbook, name: &str, scope: Option<usize>, expression: &str) {
    workbook.define_name(sheetrs_core::NamedExpression {
        name: name.to_owned(),
        scope,
        expression: expression.to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
}

fn add_name(name: &str, expression: &str, sheet: Option<&str>) -> Op {
    Op::AddName {
        name: name.to_owned(),
        expression: expression.to_owned(),
        sheet: sheet.map(str::to_owned),
    }
}

fn sheet_names_of(workbook: &Workbook) -> Vec<String> {
    workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect()
}

/// The sheets of the copy tests: formulas that read their own sheet, another one, a range of
/// sheets, names of the sheet and names of the workbook.
fn copy_sheets() -> Vec<SheetSpec> {
    vec![
        sheet(
            "S1",
            &[
                ("A1", CellInput::Number(1.0)),
                ("A2", CellInput::Number(2.0)),
                ("A3", CellInput::Number(3.0)),
                ("A4", CellInput::Text("t".to_owned())),
                ("B1", formula("=A1")),
                ("B2", formula("=$S1.A2")),
                ("B3", formula("=$S2.A1")),
                ("B4", formula("=SUM(A1:A3)")),
                ("B5", formula("=SUM($S1.A1:A3)")),
                ("B6", formula("=SUM($S1.A1:$S2.A1)")),
                ("B7", formula("=SUM(GLOB)")),
                ("B8", formula("=LOC")),
                ("B9", formula("=INDIRECT(\"A1\")")),
                ("B10", formula("=LOCB")),
                ("B11", formula("=GOTHER")),
            ],
        ),
        sheet(
            "S2",
            &[
                ("A1", CellInput::Number(10.0)),
                ("A2", formula("=$S1.A1")),
                ("A3", formula("=SUM($S1.A1:A3)")),
                ("A4", formula("=LOC")),
            ],
        ),
        sheet("S3", &[("A1", formula("=SUM($S1.A1:$S2.A1)"))]),
        sheet("S4", &[]),
    ]
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn sheet_copy_keeps_cells_names_hidden_rows() -> TestResult {
    for position in [0_u32, 1, 2, 4, 99] {
        let case = Case {
            name: "duplicate_sheet".to_owned(),
            sheets: copy_sheets(),
            ops: vec![
                add_name("GLOB", "$S1.$A$1:$A$3", None),
                add_name("GOTHER", "$S2.$A$1", None),
                add_name("LOC", "$S1.$A$2", Some("S1")),
                add_name("LOCB", "$S2.$A$1", Some("S1")),
                add_name("LOC", "$S1.$A$3", Some("S2")),
                Op::HideRows {
                    sheet: "S1".to_owned(),
                    rows: "3".to_owned(),
                },
                Op::DuplicateSheet {
                    sheet: "S1".to_owned(),
                    name: Some("C".to_owned()),
                    position,
                },
                Op::RecalculateHard,
            ],
            reads: vec![
                read("S1", "A1:B11"),
                read("C", "A1:B11"),
                read("S2", "A1:A4"),
                read("S3", "A1:A1"),
            ],
        };
        let (mut found, names, workbook) = compare(
            case,
            |workbook| {
                define(workbook, "GLOB", None, "S1!$A$1:$A$3");
                define(workbook, "GOTHER", None, "S2!$A$1");
                define(workbook, "LOC", Some(0), "S1!$A$2");
                define(workbook, "LOCB", Some(0), "S2!$A$1");
                define(workbook, "LOC", Some(1), "S1!$A$3");
                // The ranges of sheets are written as the model reads them.
                for (sheet, pos) in [
                    (0, CellPos { row: 5, col: 1 }),
                    (2, CellPos { row: 0, col: 0 }),
                ] {
                    workbook
                        .set_formula_text(sheet, pos, "SUM(S1:S2!A1)", false)
                        .expect("the sheet is there");
                }
                apply(workbook, &ops::hide_rows("S1", 2..3)).expect("the rows are hidden");
            },
            &[Operation::DuplicateSheet {
                sheet: "S1".to_owned(),
                name: Some("C".to_owned()),
                position: usize::try_from(position)?,
            }],
            calculate,
            &[],
            true,
        )?;
        let (ours, theirs) = (names_of_model(&workbook), names_of_oracle(&names));
        if ours != theirs {
            found.push(format!("names: oracle {theirs:?}, ours {ours:?}"));
        }
        assert!(
            found.is_empty(),
            "position {position}\n{}",
            found.join("\n")
        );
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn sheet_copy_with_names_that_read_names_and_ranges_of_sheets() -> TestResult {
    let sheets = || {
        vec![
            sheet("S1", &[("A1", CellInput::Number(1.0))]),
            sheet(
                "S2",
                &[
                    ("A1", CellInput::Number(2.0)),
                    ("B1", formula("=SUM(CHAIN)")),
                ],
            ),
            sheet(
                "S3",
                &[
                    ("A1", CellInput::Number(3.0)),
                    ("B1", formula("=SUM(MID)")),
                    ("B2", formula("=SUM(LOCAL)")),
                ],
            ),
        ]
    };
    let mut all = Vec::new();
    for (copied, position) in [("S2", 99_u32), ("S1", 99), ("S3", 0)] {
        let case = Case {
            name: "duplicate_sheet_names".to_owned(),
            sheets: sheets(),
            ops: vec![
                add_name("BASE", "$S2.$A$1", None),
                add_name("CHAIN", "BASE", None),
                add_name("MID", "$S1.$A$1:$S3.$A$1", None),
                add_name("LOCAL", "BASE", Some("S3")),
                Op::DuplicateSheet {
                    sheet: copied.to_owned(),
                    name: Some("C".to_owned()),
                    position,
                },
                Op::RecalculateHard,
            ],
            reads: vec![read("S2", "A1:B1"), read("S3", "A1:B2"), read("C", "A1:B2")],
        };
        let (mut found, names, workbook) = compare(
            case,
            |workbook| {
                define(workbook, "BASE", None, "S2!$A$1");
                define(workbook, "CHAIN", None, "BASE");
                define(workbook, "MID", None, "S1:S3!$A$1");
                define(workbook, "LOCAL", Some(2), "BASE");
            },
            &[Operation::DuplicateSheet {
                sheet: copied.to_owned(),
                name: Some("C".to_owned()),
                position: usize::try_from(position)?,
            }],
            calculate,
            &[],
            true,
        )?;
        let mut ours = names_of_model(&workbook);
        ours.sort();
        let theirs = deletion_names_of_the_oracle(&names);
        if ours != theirs {
            found.push(format!("names: oracle {theirs:?}, ours {ours:?}"));
        }
        all.extend(found.iter().map(|line| format!("copy {copied}: {line}")));
    }
    assert!(all.is_empty(), "\n{}", all.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn copy_keeps_hidden_rows_shown() -> TestResult {
    let operations = || {
        [
            ops::hide_rows("S1", 1..3),
            Operation::hide_sheet("S1"),
            Operation::DuplicateSheet {
                sheet: "S1".to_owned(),
                name: Some("C".to_owned()),
                position: 99,
            },
            Operation::DuplicateSheet {
                sheet: "S2".to_owned(),
                name: Some("D".to_owned()),
                position: 0,
            },
        ]
    };
    let case = Case {
        name: "duplicate_sheet_state".to_owned(),
        sheets: vec![
            sheet(
                "S1",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("A2", CellInput::Number(2.0)),
                    ("A3", CellInput::Number(3.0)),
                ],
            ),
            sheet("S2", &[("A1", CellInput::Number(1.0))]),
        ],
        ops: vec![
            Op::HideRows {
                sheet: "S1".to_owned(),
                rows: "2:3".to_owned(),
            },
            Op::HideSheet {
                sheet: "S1".to_owned(),
            },
            Op::DuplicateSheet {
                sheet: "S1".to_owned(),
                name: Some("C".to_owned()),
                position: 99,
            },
            Op::DuplicateSheet {
                sheet: "S2".to_owned(),
                name: Some("D".to_owned()),
                position: 0,
            },
        ],
        reads: vec![],
    };
    let mut workbook = workbook_of(&case, &[])?;
    for operation in operations() {
        apply(&mut workbook, &operation)?;
    }
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    let theirs: Vec<(String, bool, Vec<u32>)> = observed
        .sheets
        .iter()
        .map(|state| (state.name.clone(), state.visible, state.hidden_rows.clone()))
        .collect();
    let ours: Vec<(String, bool, Vec<u32>)> = workbook
        .sheets()
        .map(|view| {
            (
                view.name().to_owned(),
                view.visibility() == sheetrs_core::Visibility::Visible,
                hidden_in_model(&workbook, view.name()),
            )
        })
        .collect();
    assert_eq!(ours, theirs);
    Ok(())
}

const MISSING_COPY_NAMES: [&str; 3] = ["a[b", "S1", "New"];

fn messages_of_the_copies_of_a_missing_sheet() -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let cases: Vec<Case> = MISSING_COPY_NAMES
        .iter()
        .map(|name| Case {
            name: (*name).to_owned(),
            sheets: vec![sheet("S1", &[]), sheet("S2", &[])],
            ops: vec![Op::DuplicateSheet {
                sheet: "Nope".to_owned(),
                name: Some((*name).to_owned()),
                position: 0,
            }],
            reads: vec![],
        })
        .collect();
    Ok(oracle::run(&cases)?
        .results
        .into_iter()
        .map(|outcome| match outcome {
            oracle::Outcome::Failed { error, .. } => error,
            oracle::Outcome::Observed(_) => "accepted".to_owned(),
        })
        .collect())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_oracle_refuses_the_copy_of_a_missing_sheet_with_a_runtime_exception() -> TestResult {
    let messages = messages_of_the_copies_of_a_missing_sheet()?;
    assert!(messages[0].starts_with("com.sun.star.uno.RuntimeException"));
    Ok(())
}

/// One error for the three: the oracle does not say which fault it found.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_oracle_gives_one_error_for_the_copy_of_a_missing_sheet_whatever_the_name() -> TestResult {
    let messages = messages_of_the_copies_of_a_missing_sheet()?;
    assert!(messages.iter().all(|message| *message == messages[0]));
    Ok(())
}

#[test]
fn the_copy_of_a_missing_sheet_is_refused_as_a_missing_sheet_whatever_the_name() {
    for name in MISSING_COPY_NAMES {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("S1").finish();
        workbook.sheet_builder("S2").finish();
        let result = apply(
            &mut workbook,
            &Operation::DuplicateSheet {
                sheet: "Nope".to_owned(),
                name: Some(name.to_owned()),
                position: 0,
            },
        );
        assert!(matches!(result, Err(Error::NoSuchSheet(_))), "{name}");
    }
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn unnamed_copy_takes_first_free_number() -> TestResult {
    let sources = ["S1", "S1", "S1", "My Sheet", "S1_2"];
    let case = Case {
        name: "duplicate_sheet_numbering".to_owned(),
        sheets: vec![
            sheet("S1", &[]),
            sheet("My Sheet", &[]),
            sheet("my sheet_2", &[]),
            sheet("S1_3", &[]),
        ],
        ops: sources
            .iter()
            .map(|source| Op::DuplicateSheet {
                sheet: (*source).to_owned(),
                name: None,
                position: 99,
            })
            .collect(),
        reads: vec![],
    };
    let mut workbook = workbook_of(&case, &[])?;
    for source in sources {
        apply(
            &mut workbook,
            &Operation::DuplicateSheet {
                sheet: source.to_owned(),
                name: None,
                position: 99,
            },
        )?;
    }
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    let theirs: Vec<String> = observed
        .sheets
        .iter()
        .map(|state| state.name.clone())
        .collect();
    assert_eq!(sheet_names_of(&workbook), theirs);
    Ok(())
}

/// The copies of a sheet that are attempted, as the sheet, the name of the copy and what the copy
/// gives: that it exists, that it is invalid, that the sheet is missing, or that it is accepted.
const COPY_ATTEMPTS: [(&str, &str, &str); 10] = [
    ("S1", "S2", "exists"),
    ("S1", "s2", "exists"),
    ("S1", "S1", "exists"),
    ("S1", "", "invalid"),
    ("S1", "a/b", "invalid"),
    ("S1", "'q", "invalid"),
    ("S1", "q'", "invalid"),
    ("S1", "a]b", "invalid"),
    ("Missing", "Z", "missing"),
    ("S1", "a'q", "accepted"),
];

fn two_sheets() -> Vec<SheetSpec> {
    vec![sheet("S1", &[]), sheet("S2", &[])]
}

fn duplicated(
    source: &str,
    name: &str,
) -> Result<(Workbook, Result<(), Error>), Box<dyn std::error::Error>> {
    let mut workbook = workbook_of(
        &Case {
            name: String::new(),
            sheets: two_sheets(),
            ops: vec![],
            reads: vec![],
        },
        &[],
    )?;
    let result = apply(
        &mut workbook,
        &Operation::DuplicateSheet {
            sheet: source.to_owned(),
            name: Some(name.to_owned()),
            position: 0,
        },
    );
    Ok((workbook, result))
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_oracle_refuses_the_copies_that_the_model_refuses() -> TestResult {
    for (source, name, expected) in COPY_ATTEMPTS {
        let case = Case {
            name: "duplicate_sheet_errors".to_owned(),
            sheets: two_sheets(),
            ops: vec![Op::DuplicateSheet {
                sheet: source.to_owned(),
                name: Some(name.to_owned()),
                position: 0,
            }],
            reads: vec![],
        };
        let accepted_by_oracle = oracle::run(&[case])?.into_observed().is_ok();
        assert_eq!(accepted_by_oracle, expected == "accepted", "{name:?}");
    }
    Ok(())
}

#[test]
fn a_refused_copy_gives_the_error_of_its_cause() -> TestResult {
    for (source, name, expected) in COPY_ATTEMPTS {
        let (_, result) = duplicated(source, name)?;
        match expected {
            "exists" => assert!(matches!(result, Err(Error::SheetExists(_))), "{name:?}"),
            "invalid" => assert!(
                matches!(result, Err(Error::InvalidSheetName { .. })),
                "{name:?}"
            ),
            "missing" => assert!(matches!(result, Err(Error::NoSuchSheet(_))), "{name:?}"),
            _ => assert!(result.is_ok(), "{name:?}"),
        }
    }
    Ok(())
}

#[test]
fn a_copy_with_a_refused_name_stays_under_the_default_name() -> TestResult {
    for (source, name, expected) in COPY_ATTEMPTS {
        if expected == "accepted" {
            continue;
        }
        let (workbook, _) = duplicated(source, name)?;
        // Position 0, and `_2` after the name of the source.
        let copy = format!("{source}_2");
        let names = if expected == "missing" {
            vec!["S1", "S2"]
        } else {
            vec![copy.as_str(), "S1", "S2"]
        };
        assert_eq!(sheet_names_of(&workbook), names, "{name:?}");
    }
    Ok(())
}

/// The workbook as XLSX writes it and reads it back, so that its sheets have the part around
/// their cells where the model keeps the columns.
fn through_xlsx(workbook: &Workbook) -> Workbook {
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(workbook, &mut bytes).expect("the workbook is written");
    bytes.set_position(0);
    sheetrs_xlsx::read(bytes).expect("the workbook is read")
}

/// The columns of the sheet that the model hides, from zero.
fn hidden_columns_in_model(workbook: &Workbook, sheet: &str) -> Vec<u32> {
    workbook.sheet(sheet).map_or_default(|view| {
        view.column_attrs()
            .filter(|(_, _, attrs)| attrs.visibility.is_hidden())
            .flat_map(|(first, last, _)| first..=last)
            .collect()
    })
}

/// A change of columns, by the letters the oracle takes.
enum Step {
    Hide(&'static str),
    Show(&'static str),
    Add(&'static str),
    Delete(&'static str),
}

/// The first column from zero and how many a span of letters has.
fn column_run(spec: &str) -> Result<(u32, u32), Box<dyn std::error::Error>> {
    let (first, last) = spec.split_once(':').unwrap_or((spec, spec));
    let (first, last) = (at(&format!("{first}1"))?.col, at(&format!("{last}1"))?.col);
    Ok((first, last - first + 1))
}

/// The operation of the oracle and the one of the model for a step.
fn both_sides(step: &Step) -> Result<(Op, Operation), Box<dyn std::error::Error>> {
    let sheet = "S1".to_owned();
    let (spec, kind) = match step {
        Step::Hide(spec) => (spec, 0),
        Step::Show(spec) => (spec, 1),
        Step::Add(spec) => (spec, 2),
        Step::Delete(spec) => (spec, 3),
    };
    let (first, count) = column_run(spec)?;
    let columns = (*spec).to_owned();
    Ok(match kind {
        0 => (
            Op::HideColumns {
                sheet: sheet.clone(),
                columns,
            },
            ops::hide_columns(&sheet, first..first + count),
        ),
        1 => (
            Op::ShowColumns {
                sheet: sheet.clone(),
                columns,
            },
            ops::show_columns(&sheet, first..first + count),
        ),
        2 => (
            Op::AddColumns {
                sheet: sheet.clone(),
                columns,
            },
            ops::insert_columns(&sheet, first..first + count),
        ),
        _ => (
            Op::DeleteColumns {
                sheet: sheet.clone(),
                columns,
            },
            ops::delete_columns(&sheet, first..first + count),
        ),
    })
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn hidden_columns_follow_columns() -> TestResult {
    use Step::{Add, Delete, Hide, Show};
    let scenarios: Vec<Vec<Step>> = vec![
        vec![Hide("B:C"), Show("C")],
        vec![Hide("B:C"), Hide("C:E"), Show("A"), Show("G:J")],
        vec![Hide("B:C"), Show("B:C"), Hide("C:D")],
        vec![Hide("B"), Hide("D"), Show("B:D")],
        vec![Hide("B:C"), Add("C")],
        vec![Hide("B:C"), Add("B")],
        vec![Hide("B:C"), Add("D")],
        vec![Hide("B:C"), Add("A")],
        vec![Hide("B:C"), Add("C:D")],
        vec![Hide("A"), Add("A")],
        vec![Hide("B:E"), Delete("C")],
        vec![Hide("B:E"), Delete("A:C")],
        vec![Hide("B:E"), Delete("D:F")],
        vec![Hide("B:C"), Delete("B:C")],
        vec![Hide("B:C"), Delete("D")],
        vec![Hide("B:C"), Add("C"), Show("C"), Delete("B")],
    ];
    let spec = || SheetSpec {
        name: "S1".to_owned(),
        cells: ["A1", "F1", "L1"]
            .into_iter()
            .map(|address| (address.to_owned(), CellInput::Number(1.0)))
            .collect(),
    };
    let mut cases = Vec::new();
    let mut models = Vec::new();
    for steps in &scenarios {
        let mut ops = Vec::new();
        let case = Case {
            name: "hidden_columns".to_owned(),
            sheets: vec![spec()],
            ops: vec![],
            reads: vec![],
        };
        let mut workbook = through_xlsx(&workbook_of(&case, &[])?);
        for step in steps {
            let (op, operation) = both_sides(step)?;
            ops.push(op);
            apply(&mut workbook, &operation)?;
        }
        cases.push(Case {
            name: "hidden_columns".to_owned(),
            sheets: vec![spec()],
            ops,
            reads: vec![],
        });
        models.push(workbook);
    }
    let observed = oracle::run(&cases)?.into_observed()?;
    for ((observed, workbook), steps) in observed.iter().zip(&models).zip(&scenarios) {
        let label: Vec<String> = steps
            .iter()
            .map(|step| match step {
                Step::Hide(spec) => format!("hide {spec}"),
                Step::Show(spec) => format!("show {spec}"),
                Step::Add(spec) => format!("add {spec}"),
                Step::Delete(spec) => format!("delete {spec}"),
            })
            .collect();
        assert_eq!(
            observed.sheets[0].hidden_columns,
            hidden_columns_in_model(workbook, "S1"),
            "{}",
            label.join(", ")
        );
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn hidden_columns_leave_results_unchanged() -> TestResult {
    let case = Case {
        name: "hidden_columns_subtotal".to_owned(),
        sheets: vec![sheet(
            "S1",
            &[
                ("A1", CellInput::Number(1.0)),
                ("B1", CellInput::Number(2.0)),
                ("C1", CellInput::Number(4.0)),
                ("D1", CellInput::Number(8.0)),
                ("E1", CellInput::Number(16.0)),
                ("A3", formula("=SUBTOTAL(109;A1:E1)")),
                ("A4", formula("=SUBTOTAL(9;A1:E1)")),
                ("A5", formula("=AGGREGATE(9;5;A1:E1)")),
                ("A6", formula("=SUBTOTAL(103;A1:E1)")),
                ("A7", formula("=SUBTOTAL(109;A1:E2)")),
                ("A8", formula("=COLUMNS(A1:E1)")),
            ],
        )],
        ops: vec![
            Op::HideColumns {
                sheet: "S1".to_owned(),
                columns: "B:C".to_owned(),
            },
            Op::RecalculateHard,
        ],
        reads: vec![read("S1", "A3:A8")],
    };
    let (found, _, _) = compare(
        case,
        |workbook| {
            *workbook = through_xlsx(workbook);
            // XLSX writes the functions of later versions of Excel with a prefix.
            workbook
                .set_formula_text(
                    0,
                    CellPos { row: 4, col: 0 },
                    "_xlfn.AGGREGATE(9,5,A1:E1)",
                    true,
                )
                .expect("the sheet is there");
        },
        &[ops::hide_columns("S1", 1..3)],
        |workbook| {
            apply(
                workbook,
                &Operation::CalculateAll {
                    now: sheetrs_calc::Clock::Fixed(45_000.0),
                },
            )
            .expect("every formula calculates");
        },
        &[],
        true,
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

fn hiding_case(name: &str, ops: Vec<Op>) -> Case {
    Case {
        name: name.to_owned(),
        sheets: vec![sheet(
            "S1",
            &[
                ("B1", CellInput::Number(2.0)),
                ("A3", formula("=CELL(\"width\";B1)")),
                ("A4", formula("=SUM(B1:C1)")),
            ],
        )],
        ops,
        reads: vec![read("S1", "A3:A4")],
    }
}

/// What the oracle reads in A3:A4 of the sheet with a column shown, a column hidden and
/// calculated, and a column hidden and calculated hard.
fn hidden_column_observations() -> Result<Vec<Observed>, Box<dyn std::error::Error>> {
    let hide = || Op::HideColumns {
        sheet: "S1".to_owned(),
        columns: "B".to_owned(),
    };
    Ok(oracle::run(&[
        hiding_case("shown", vec![Op::RecalculateHard]),
        hiding_case("hidden_soft", vec![hide(), Op::Recalculate]),
        hiding_case("hidden_hard", vec![hide(), Op::RecalculateHard]),
    ])?
    .into_observed()?)
}

fn width_of(observed: &[Observed], index: usize) -> f64 {
    match observed[index].reads[0].cells[0][0] {
        CellValue::Number { v, .. } => v,
        ref other => panic!("not a number: {other:?}"),
    }
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_width_of_a_shown_column_is_not_zero() -> TestResult {
    let observed = hidden_column_observations()?;
    assert!(width_of(&observed, 0) > 0.0);
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_oracle_keeps_the_width_of_a_hidden_column_until_a_hard_calculation() -> TestResult {
    let observed = hidden_column_observations()?;
    assert_eq!(
        width_of(&observed, 1).to_bits(),
        width_of(&observed, 0).to_bits()
    );
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_oracle_gives_zero_as_the_width_of_a_hidden_column_after_a_hard_calculation() -> TestResult {
    let observed = hidden_column_observations()?;
    assert_eq!(width_of(&observed, 2).to_bits(), 0.0_f64.to_bits());
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_sum_over_a_hidden_column_is_the_same_after_a_calculation() -> TestResult {
    let observed = hidden_column_observations()?;
    assert_eq!(
        observed[1].reads[0].cells[1][0],
        observed[0].reads[0].cells[1][0]
    );
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_sum_over_a_hidden_column_is_the_same_after_a_hard_calculation() -> TestResult {
    let observed = hidden_column_observations()?;
    assert_eq!(
        observed[2].reads[0].cells[1][0],
        observed[0].reads[0].cells[1][0]
    );
    Ok(())
}

/// The model leaves the formulas as they were: the office does not read the width again until a
/// hard calculation.
#[test]
fn hiding_a_column_leaves_the_formulas_as_they_were() -> TestResult {
    let mut workbook = workbook_of(&hiding_case("model", Vec::new()), &[])?;
    apply(&mut workbook, &ops::hide_columns("S1", 1..2))?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    for row in [2, 3] {
        let held = view.get(CellPos { row, col: 0 }).ok_or("no formula")?;
        assert!(!held.stale, "A{}", row + 1);
    }
    Ok(())
}

/// A step of a clipboard scenario: what the oracle does, what the model does, and whether the
/// office leaves the workbook as it was (it refuses without a word) and the model refuses with an
/// error.
struct Clip {
    oracle: Op,
    model: Operation,
    refused: bool,
}

/// The reference of the model for a range as the oracle takes it: cells (`A1:C3`), rows (`2:3`)
/// or columns (`B:C`).
fn clip_reference(
    sheet: &str,
    range: &str,
) -> Result<sheetrs_ops::Reference, Box<dyn std::error::Error>> {
    let (first, last) = range.split_once(':').unwrap_or((range, range));
    if first.chars().all(|c| c.is_ascii_digit()) {
        let (first, last): (u32, u32) = (first.parse()?, last.parse()?);
        return Ok(sheetrs_ops::RowsRef {
            sheet: sheet.to_owned(),
            first: first - 1,
            count: last - first + 1,
        }
        .into());
    }
    if first.chars().all(|c| c.is_ascii_alphabetic()) {
        let (first, count) = column_run(range)?;
        return Ok(sheetrs_ops::ColumnsRef {
            sheet: sheet.to_owned(),
            first,
            count,
        }
        .into());
    }
    Ok(sheetrs_ops::CellsRef {
        sheet: sheet.to_owned(),
        first: at(first)?,
        last: at(last)?,
    }
    .into())
}

fn copy_step(sheet: &str, range: &str) -> Result<Clip, Box<dyn std::error::Error>> {
    Ok(Clip {
        oracle: Op::Copy {
            sheet: sheet.to_owned(),
            range: range.to_owned(),
        },
        model: Operation::Copy {
            target: (clip_reference(sheet, range)?).into(),
        },
        refused: false,
    })
}

fn cut_step(sheet: &str, range: &str) -> Result<Clip, Box<dyn std::error::Error>> {
    Ok(Clip {
        oracle: Op::Cut {
            sheet: sheet.to_owned(),
            range: range.to_owned(),
        },
        model: Operation::Cut {
            target: (clip_reference(sheet, range)?).into(),
        },
        refused: false,
    })
}

fn paste_step(sheet: &str, cell: &str) -> Result<Clip, Box<dyn std::error::Error>> {
    Ok(Clip {
        oracle: Op::Paste {
            sheet: sheet.to_owned(),
            cell: cell.to_owned(),
        },
        model: Operation::Paste {
            target: (clip_reference(sheet, cell)?).into(),
        },
        refused: false,
    })
}

fn clear_step(sheet: &str, range: &str) -> Result<Clip, Box<dyn std::error::Error>> {
    Ok(Clip {
        oracle: Op::Clear {
            sheet: sheet.to_owned(),
            range: range.to_owned(),
        },
        model: Operation::Clear {
            target: (clip_reference(sheet, range)?).into(),
            notes: Notes::Keep,
        },
        refused: false,
    })
}

fn to_values_step(sheet: &str, range: &str) -> Result<Clip, Box<dyn std::error::Error>> {
    Ok(Clip {
        oracle: Op::ToValues {
            sheet: sheet.to_owned(),
            range: range.to_owned(),
        },
        model: Operation::ToValues {
            target: (clip_reference(sheet, range)?).into(),
        },
        refused: false,
    })
}

/// A paste that the office does not do and the model refuses.
fn refused_paste(sheet: &str, cell: &str) -> Result<Clip, Box<dyn std::error::Error>> {
    Ok(Clip {
        refused: true,
        ..paste_step(sheet, cell)?
    })
}

/// A clipboard scenario: the sheets, the names (in the grammar of the oracle), the backgrounds
/// (the model gives the style the number of the color), the arrays (sheet, first cell, last cell
/// and formula of the oracle), the steps and what to read afterwards.
struct Scenario {
    name: &'static str,
    sheets: Vec<SheetSpec>,
    names: Vec<(&'static str, &'static str)>,
    backgrounds: Vec<(&'static str, &'static str, u32)>,
    arrays: Vec<(&'static str, &'static str, &'static str, &'static str)>,
    /// The text of a formula (sheet, cell, text for the model) that the model holds as it is
    /// written in XLSX: the oracle's grammar has no text for a range of sheets that `to_xlsx`
    /// would give.
    formulas: Vec<(&'static str, &'static str, &'static str)>,
    steps: Vec<Clip>,
    reads: Vec<Read>,
    /// Whether the results of the formulas are compared too, and not only their text.
    results: bool,
}

impl Scenario {
    fn new(
        name: &'static str,
        sheets: Vec<SheetSpec>,
        steps: Vec<Clip>,
        reads: &[(&str, &str)],
    ) -> Self {
        Self {
            name,
            sheets,
            names: Vec::new(),
            backgrounds: Vec::new(),
            arrays: Vec::new(),
            formulas: Vec::new(),
            steps,
            reads: reads
                .iter()
                .map(|(sheet, range)| read(sheet, range))
                .collect(),
            results: true,
        }
    }
}

/// A formula as the model compares it with the oracle's: the sheet of a reference written as
/// absolute or not, and the braces of an array, do not tell the formulas apart.
fn clip_normalized(text: &str) -> String {
    normalized(text).replace("$'", "'").replace(['{', '}'], "")
}

fn column_letters(mut col: u32) -> String {
    let mut letters = String::new();
    col += 1;
    while col > 0 {
        let rest = (col - 1) % 26;
        letters.insert(0, char::from(b'A' + u8::try_from(rest).unwrap_or(0)));
        col = (col - 1) / 26;
    }
    letters
}

/// The model after the steps of a scenario, and what is compared with the oracle.
struct Prepared {
    workbook: Workbook,
    has_backgrounds: bool,
    results: bool,
}

/// The case of the oracle for a scenario, and the model after the steps of the scenario.
fn prepare(scenario: Scenario) -> Result<(Case, Prepared), Box<dyn std::error::Error>> {
    let Scenario {
        name,
        sheets,
        names,
        backgrounds,
        arrays,
        formulas,
        steps,
        reads,
        results,
    } = scenario;
    let mut ops = Vec::new();
    for (defined, expression) in &names {
        ops.push(add_name(defined, expression, None));
    }
    for (sheet, cell, color) in &backgrounds {
        ops.push(Op::SetBackground {
            sheet: (*sheet).to_owned(),
            range: (*cell).to_owned(),
            color: *color,
        });
    }
    for (sheet, first, last, text) in &arrays {
        ops.push(Op::SetArray {
            sheet: (*sheet).to_owned(),
            range: format!("{first}:{last}"),
            formula: (*text).to_owned(),
        });
    }
    let (oracle_steps, model_steps): (Vec<Op>, Vec<(Operation, bool)>) = steps
        .into_iter()
        .map(|step| (step.oracle, (step.model, step.refused)))
        .unzip();
    ops.extend(oracle_steps);
    ops.push(Op::Recalculate);
    let case = Case {
        name: name.to_owned(),
        sheets,
        ops,
        reads,
    };
    let texts: Vec<String> = arrays
        .iter()
        .map(|(_, _, _, text)| to_xlsx(text.trim_start_matches('=')))
        .collect();
    let array_refs: Vec<(&str, &str, &str, &str)> = arrays
        .iter()
        .zip(&texts)
        .map(|((sheet, first, last, _), text)| (*sheet, *first, *last, text.as_str()))
        .collect();
    let mut workbook = workbook_with(&case, &[], &backgrounds, &array_refs)?;
    for (defined, expression) in &names {
        workbook.define_name(name_over(defined, &to_xlsx(&expression.replace('\'', ""))));
    }
    for (sheet, cell, text) in &formulas {
        let index = workbook
            .sheets()
            .position(|view| view.name() == *sheet)
            .ok_or("no sheet")?;
        workbook.set_formula_text(index, at(cell)?, text, true)?;
    }
    workbook.mark_formulas_stale();
    calculate(&mut workbook);
    let clipboard = Clipboard::new();
    for (operation, refused) in &model_steps {
        let outcome = sheetrs_ops::apply(
            &mut workbook,
            operation,
            sheetrs_ops::Clock::Local,
            &clipboard,
        );
        assert_eq!(
            outcome.is_err(),
            *refused,
            "{name}: {operation:?} gave {outcome:?}"
        );
    }
    calculate(&mut workbook);
    let prepared = Prepared {
        workbook,
        has_backgrounds: !backgrounds.is_empty(),
        results,
    };
    Ok((case, prepared))
}

/// The cells with a background in the oracle and in the model, when they differ.
fn background_differences(observed: &Observed, workbook: &Workbook) -> Option<String> {
    let mut theirs: Vec<(String, String, u32)> = observed
        .backgrounds
        .iter()
        .map(|state| (state.sheet.clone(), state.cell.clone(), state.color))
        .collect();
    theirs.sort();
    let mut ours: Vec<(String, String, u32)> = Vec::new();
    for view in workbook.sheets() {
        for (pos, style) in view.styled_cells() {
            ours.push((
                view.name().to_owned(),
                format!("{}{}", column_letters(pos.col), pos.row + 1),
                style,
            ));
        }
    }
    ours.sort();
    (theirs != ours).then(|| format!("backgrounds: oracle {theirs:?}, ours {ours:?}"))
}

/// What differs between what the oracle observed for a scenario and the model.
fn scenario_differences(
    observed: &Observed,
    reads: &[(String, String)],
    prepared: &Prepared,
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let workbook = &prepared.workbook;
    let mut found = Vec::new();
    for (read, (sheet_name, range)) in observed.reads.iter().zip(reads) {
        let (from, _) = range.split_once(':').unwrap_or((range, range));
        let from = at(from)?;
        for (row_offset, line) in read.cells.iter().enumerate() {
            for (col_offset, oracle_cell) in line.iter().enumerate() {
                let pos = CellPos {
                    row: from.row + u32::try_from(row_offset)?,
                    col: from.col + u32::try_from(col_offset)?,
                };
                let ours = shown(workbook, sheet_name, pos);
                let same = match (formula_of(oracle_cell), formula_of(&ours)) {
                    (Some(a), Some(b)) => {
                        clip_normalized(a) == clip_normalized(b)
                            && (!prepared.results || values_match(oracle_cell, &ours))
                    }
                    (None, None) => values_match(oracle_cell, &ours),
                    _ => false,
                };
                if !same {
                    found.push(format!(
                        "{sheet_name}!{}{}: oracle {oracle_cell:?}, ours {ours:?}",
                        column_letters(pos.col),
                        pos.row + 1
                    ));
                }
            }
        }
    }
    let (theirs, ours) = (
        names_of_oracle(&observed.named_ranges),
        names_of_model(workbook),
    );
    if theirs != ours {
        found.push(format!("names: oracle {theirs:?}, ours {ours:?}"));
    }
    if prepared.has_backgrounds {
        found.extend(background_differences(observed, workbook));
    }
    for state in &observed.sheets {
        let ours = hidden_in_model(workbook, &state.name);
        if state.hidden_rows != ours {
            found.push(format!(
                "{}: hidden rows: oracle {:?}, ours {ours:?}",
                state.name, state.hidden_rows
            ));
        }
    }
    Ok(found)
}

/// What the cells of the reads, the names and the backgrounds are in the oracle and in the model
/// after the steps of each scenario; the differences found, each with the name of its scenario.
fn clipboard_differences(
    scenarios: Vec<Scenario>,
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let mut cases = Vec::new();
    let mut models = Vec::new();
    for scenario in scenarios {
        let (case, prepared) = prepare(scenario)?;
        models.push(prepared);
        cases.push(case);
    }
    let observed = oracle::run(&cases)?.into_observed()?;
    let mut found = Vec::new();
    for ((observed, case), prepared) in observed.iter().zip(&cases).zip(&models) {
        let reads: Vec<(String, String)> = case
            .reads
            .iter()
            .map(|read| (read.sheet.clone(), read.range.clone()))
            .collect();
        for difference in scenario_differences(observed, &reads, prepared)? {
            found.push(format!("{}: {difference}", case.name));
        }
    }
    Ok(found)
}

/// The cells of the clipboard scenarios: numbers and formulas that read inside A1:C3, outside it,
/// another sheet and ranges of rows, columns and sheets.
fn clip_sheets(first: &[(&str, CellInput)]) -> Vec<SheetSpec> {
    vec![
        sheet("S1", first),
        sheet("S2", &[("A1", CellInput::Number(10.0))]),
        sheet("S3", &[("A1", CellInput::Number(100.0))]),
    ]
}

fn number(value: f64) -> CellInput {
    CellInput::Number(value)
}

fn block_cells() -> Vec<(&'static str, CellInput)> {
    vec![
        ("A1", number(1.0)),
        ("B1", number(2.0)),
        ("C1", number(3.0)),
        ("A2", formula("=A1+B1")),
        ("B2", formula("=$A$1+B1")),
        ("C2", formula("=$S2.A1+1")),
        ("A3", formula("=SUM(A1:B1)")),
        ("B3", formula("=SUM(A1:C1)")),
        ("E1", formula("=A1+B1")),
        ("E2", formula("=SUM(A1:B2)")),
        ("E3", formula("=SUM(A1:A9)")),
        ("E4", formula("=C2")),
        ("E5", formula("=$S2.A1")),
    ]
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn copy_formulas_read_new_place() -> TestResult {
    let cells = block_cells();
    let reads = [("S1", "A1:E9"), ("S2", "A1:E9")];
    let mut same_sheet = Scenario::new(
        "copy_same_sheet",
        clip_sheets(&cells),
        vec![copy_step("S1", "A1:C3")?, paste_step("S1", "A6")?],
        &reads,
    );
    same_sheet.backgrounds = vec![("S1", "A1", 7)];
    let mut other_sheet = Scenario::new(
        "copy_other_sheet",
        clip_sheets(&cells),
        vec![copy_step("S1", "A1:C3")?, paste_step("S2", "B5")?],
        &reads,
    );
    other_sheet.backgrounds = vec![("S1", "A1", 7)];
    let overlap = Scenario::new(
        "copy_overlap",
        clip_sheets(&cells),
        vec![copy_step("S1", "A1:C3")?, paste_step("S1", "B2")?],
        &reads,
    );
    // The clipboard stays after a paste and after other changes of the workbook.
    let twice = Scenario::new(
        "copy_twice",
        clip_sheets(&cells),
        vec![
            copy_step("S1", "A1:C3")?,
            paste_step("S1", "A6")?,
            paste_step("S1", "G1")?,
            paste_step("S3", "C3")?,
        ],
        &[("S1", "A1:J9"), ("S3", "A1:F6")],
    );
    let found = clipboard_differences(vec![same_sheet, other_sheet, overlap, twice])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn cut_empties_cells_readers_follow_paste() -> TestResult {
    let cells = block_cells();
    let reads = [("S1", "A1:E14"), ("S2", "A1:E9")];
    let mut moved = Scenario::new(
        "cut_same_sheet",
        clip_sheets(&cells),
        // The second paste is a copy of the cells as they were cut.
        vec![
            cut_step("S1", "A1:C3")?,
            paste_step("S1", "A6")?,
            paste_step("S1", "A12")?,
        ],
        &reads,
    );
    moved.backgrounds = vec![("S1", "A1", 7)];
    moved.names = vec![
        ("inside", "$S1.$A$1:$B$2"),
        ("one", "$S1.$A$1"),
        ("partial", "$S1.$A$1:$D$1"),
    ];
    let mut other_sheet = Scenario::new(
        "cut_other_sheet",
        clip_sheets(&cells),
        vec![cut_step("S1", "A1:C3")?, paste_step("S2", "B5")?],
        &reads,
    );
    other_sheet.backgrounds = vec![("S1", "A1", 7)];
    let mut one_cell = Scenario::new(
        "cut_one_cell",
        clip_sheets(&cells),
        vec![cut_step("S1", "A1")?, paste_step("S1", "G1")?],
        &reads,
    );
    one_cell.names = vec![("one", "$S1.$A$1"), ("partial", "$S1.$A$1:$C$1")];
    let in_place = Scenario::new(
        "cut_in_place",
        clip_sheets(&cells),
        vec![cut_step("S1", "A1:B2")?, paste_step("S1", "A1")?],
        &reads,
    );
    let overlapping = Scenario::new(
        "cut_overlapping",
        clip_sheets(&cells),
        vec![cut_step("S1", "A1:B2")?, paste_step("S1", "B2")?],
        &reads,
    );
    // A formula that reads the cell a paste overwrites keeps reading it.
    let over_read = Scenario::new(
        "cut_over_a_cell_that_is_read",
        clip_sheets(&[
            ("A1", number(1.0)),
            ("B1", number(5.0)),
            ("C1", formula("=B1*2")),
            ("D1", formula("=SUM(A1:B1)")),
            ("E1", formula("=SUM(B1:C1)")),
        ]),
        vec![cut_step("S1", "A1")?, paste_step("S1", "B1")?],
        &[("S1", "A1:F2")],
    );
    // A formula that moves to another sheet keeps reading its own.
    let formula_moves = Scenario::new(
        "cut_a_formula_to_another_sheet",
        clip_sheets(&[
            ("A1", number(1.0)),
            ("B1", number(2.0)),
            ("C1", formula("=A1+B1")),
        ]),
        vec![cut_step("S1", "C1")?, paste_step("S2", "C3")?],
        &[("S1", "A1:E2"), ("S2", "A1:E5")],
    );
    let found = clipboard_differences(vec![
        moved,
        other_sheet,
        one_cell,
        in_place,
        overlapping,
        over_read,
        formula_moves,
    ])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn cut_and_copy_between_sheets_whose_names_need_quotes() -> TestResult {
    let books = || {
        vec![
            sheet(
                "My Sheet",
                &[
                    ("A1", number(1.0)),
                    ("B1", number(2.0)),
                    ("C1", formula("=A1+B1")),
                    ("A2", formula("=$'O''Brien'.A1")),
                    ("B2", formula("=SUM($'My Sheet'.A1:B1)")),
                ],
            ),
            sheet(
                "O'Brien",
                &[
                    ("A1", number(10.0)),
                    ("D1", formula("=$'My Sheet'.A1*2")),
                    ("D2", formula("=SUM($'My Sheet'.A1:C1)")),
                ],
            ),
        ]
    };
    let reads = [("My Sheet", "A1:G9"), ("O'Brien", "A1:G9")];
    let cut_over = Scenario::new(
        "cut_to_a_sheet_with_an_apostrophe",
        books(),
        vec![cut_step("My Sheet", "A1:C2")?, paste_step("O'Brien", "B5")?],
        &reads,
    );
    let copy_over = Scenario::new(
        "copy_to_a_sheet_with_an_apostrophe",
        books(),
        vec![
            copy_step("My Sheet", "A1:C2")?,
            paste_step("O'Brien", "B5")?,
        ],
        &reads,
    );
    let cut_back = Scenario::new(
        "cut_from_a_sheet_with_an_apostrophe",
        books(),
        vec![cut_step("O'Brien", "A1:D2")?, paste_step("My Sheet", "E4")?],
        &reads,
    );
    let found = clipboard_differences(vec![cut_over, copy_over, cut_back])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_cell_pasted_over_two_whole_columns_fills_them() -> TestResult {
    let cells = [("A1", number(7.0))];
    let found = clipboard_differences(vec![Scenario::new(
        "one_cell_over_two_whole_columns",
        clip_sheets(&cells),
        vec![copy_step("S1", "A1")?, paste_step("S1", "C1:D1048576")?],
        &[("S1", "C1:E2"), ("S1", "C1048575:E1048576")],
    )])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_paste_into_a_range_larger_than_the_clipboard() -> TestResult {
    let cells = [
        ("A1", number(1.0)),
        ("B1", number(2.0)),
        ("A2", number(3.0)),
        ("B2", formula("=A1+A2")),
    ];
    let mut scenarios = Vec::new();
    for (name, copied, target) in [
        ("two_cells_into_a_multiple", "A1:B1", "A5:D5"),
        ("two_cells_into_a_non_multiple", "A1:B1", "A5:E5"),
        ("a_block_into_a_multiple", "A1:B2", "A5:D8"),
        ("one_cell_into_a_range", "A1", "A5:B6"),
        ("a_block_into_a_smaller_range", "A1:B2", "A5"),
        ("a_block_into_a_wider_range", "A1:B2", "A5:F5"),
        ("a_block_into_a_taller_range", "A1:B2", "A5:A9"),
        ("a_block_into_a_range_wider_by_one", "A1:B2", "A5:C6"),
        (
            "a_block_into_a_range_larger_both_ways_not_a_multiple",
            "A1:B2",
            "A5:E7",
        ),
        (
            "a_block_into_a_range_larger_both_ways_a_multiple",
            "A1:B2",
            "A5:D8",
        ),
        ("a_column_into_a_taller_range", "A1:A2", "C5:C9"),
    ] {
        scenarios.push(Scenario::new(
            name,
            clip_sheets(&cells),
            vec![copy_step("S1", copied)?, paste_step("S1", target)?],
            &[("S1", "A1:F9")],
        ));
    }
    scenarios.push(Scenario::new(
        "a_cut_into_a_larger_range",
        clip_sheets(&cells),
        vec![cut_step("S1", "A1:B1")?, paste_step("S1", "A5:D5")?],
        &[("S1", "A1:F9")],
    ));
    let mut styled = Scenario::new(
        "a_styled_block_into_a_larger_range",
        clip_sheets(&cells),
        vec![copy_step("S1", "A1:B2")?, paste_step("S1", "A5:E7")?],
        &[("S1", "A1:F9")],
    );
    styled.backgrounds = vec![("S1", "A1", 6), ("S1", "B2", 4)];
    scenarios.push(styled);
    let found = clipboard_differences(scenarios)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_paste_of_whole_lines_into_a_larger_range() -> TestResult {
    let cells = [
        ("A1", number(1.0)),
        ("B1", number(2.0)),
        ("A2", number(3.0)),
        ("B2", formula("=A1+A2")),
    ];
    let mut scenarios = Vec::new();
    for (name, copied, target, accepted) in [
        ("rows_into_a_taller_range", "1:2", "A5:A10", true),
        ("rows_into_a_range_of_columns", "1:2", "A5:C8", false),
        (
            "rows_into_a_range_of_two_columns_one_row",
            "1:2",
            "A5:B5",
            false,
        ),
        (
            "rows_into_a_range_of_one_column_two_rows",
            "1:2",
            "B5:B6",
            false,
        ),
        ("rows_into_a_non_multiple", "1:2", "A5:A9", true),
        ("rows_into_whole_rows", "1:2", "5:10", true),
        (
            "rows_into_a_row_not_the_first_column",
            "1:2",
            "C5:C10",
            false,
        ),
        ("columns_into_a_wider_range", "A:B", "D1:G1", true),
        ("columns_into_a_range_of_rows", "A:B", "D1:G3", false),
        ("columns_into_whole_columns", "A:B", "D:G", true),
        ("columns_into_a_column_with_two_rows", "A:B", "D3:G3", false),
        ("columns_into_two_rows_one_column", "A:B", "D3:D4", false),
    ] {
        scenarios.push(Scenario::new(
            name,
            clip_sheets(&cells),
            vec![
                copy_step("S1", copied)?,
                if accepted {
                    paste_step("S1", target)?
                } else {
                    refused_paste("S1", target)?
                },
            ],
            &[("S1", "A1:H12")],
        ));
    }
    let found = clipboard_differences(scenarios)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn paste_replaces_cells_moves_styles() -> TestResult {
    let cells = [
        ("A3", number(5.0)),
        ("A6", number(7.0)),
        ("B6", number(8.0)),
        ("C6", number(9.0)),
        ("A8", number(1.0)),
    ];
    // B3 and C3 hold nothing but a style; B6 holds a value and a style.
    let mut empties = Scenario::new(
        "paste_empties_over_content",
        clip_sheets(&cells),
        vec![copy_step("S1", "A3:C3")?, paste_step("S1", "A6")?],
        &[("S1", "A1:D9")],
    );
    empties.backgrounds = vec![("S1", "B3", 4), ("S1", "C3", 4), ("S1", "B6", 3)];
    // A source without a style takes the style off what it covers.
    let mut plain = Scenario::new(
        "paste_a_cell_without_style_over_a_style",
        clip_sheets(&cells),
        vec![copy_step("S1", "A3")?, paste_step("S1", "B6")?],
        &[("S1", "A1:D9")],
    );
    plain.backgrounds = vec![("S1", "B6", 3)];
    let mut cut = Scenario::new(
        "cut_with_styles",
        clip_sheets(&cells),
        vec![cut_step("S1", "A3:C3")?, paste_step("S1", "E3")?],
        &[("S1", "A1:F9")],
    );
    cut.backgrounds = vec![("S1", "A3", 6), ("S1", "B3", 4)];
    let found = clipboard_differences(vec![empties, plain, cut])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn whole_rows_columns_paste_first_cell() -> TestResult {
    let column_cells = [
        ("A1", number(1.0)),
        ("A2", number(2.0)),
        ("B1", formula("=A1+A2")),
        ("C1", formula("=SUM(A:A)")),
        ("C2", formula("=SUM(A1:A2)")),
        ("C3", formula("=A5")),
    ];
    let row_cells = [
        ("A1", number(1.0)),
        ("A2", number(2.0)),
        ("A3", formula("=A1+A2")),
        ("C5", formula("=SUM(1:2)")),
        ("C3", formula("=SUM(A1:C2)")),
    ];
    let whole_line_refs = [
        ("A1", number(1.0)),
        ("B3", formula("=SUM(A:A)")),
        ("C3", formula("=SUM(1:1)")),
        ("D3", formula("=SUM(B:B)")),
    ];
    let copy_row = Scenario::new(
        "copy_a_row",
        clip_sheets(&row_cells),
        vec![
            copy_step("S1", "1:1")?,
            paste_step("S1", "A10")?,
            refused_paste("S1", "B10")?,
        ],
        &[("S1", "A1:E12")],
    );
    let copy_column = Scenario::new(
        "copy_a_column",
        clip_sheets(&column_cells),
        vec![
            copy_step("S1", "A:A")?,
            paste_step("S1", "E1")?,
            refused_paste("S1", "G2")?,
        ],
        &[("S1", "A1:H6")],
    );
    let cut_column = Scenario::new(
        "cut_a_column",
        clip_sheets(&column_cells),
        vec![cut_step("S1", "A:A")?, paste_step("S1", "E1")?],
        &[("S1", "A1:H6")],
    );
    let cut_row = Scenario::new(
        "cut_a_row",
        clip_sheets(&row_cells),
        vec![cut_step("S1", "1:1")?, paste_step("S1", "A7")?],
        &[("S1", "A1:E9")],
    );
    let cut_whole_line_refs = Scenario::new(
        "cut_cells_that_read_whole_lines",
        clip_sheets(&whole_line_refs),
        vec![cut_step("S1", "B3:D3")?, paste_step("S1", "B8")?],
        &[("S1", "A1:E9")],
    );
    let found = clipboard_differences(vec![
        copy_row,
        copy_column,
        cut_column,
        cut_row,
        cut_whole_line_refs,
    ])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn paste_leaves_hidden_rows_unchanged() -> TestResult {
    // A row that is hidden is copied and cut like any other, and no row of the destination is
    // hidden or shown by it.
    let hide = |sheet: &str, row: u32| Clip {
        oracle: Op::HideRows {
            sheet: sheet.to_owned(),
            rows: (row + 1).to_string(),
        },
        model: ops::hide_rows(sheet, row..row + 1),
        refused: false,
    };
    let hidden_source = Scenario::new(
        "copy_over_hidden_rows",
        clip_sheets(&block_cells()),
        vec![
            hide("S1", 1),
            hide("S1", 10),
            copy_step("S1", "A1:C3")?,
            paste_step("S1", "A10")?,
        ],
        &[("S1", "A1:E13")],
    );
    let hidden_cut = Scenario::new(
        "cut_hidden_rows",
        clip_sheets(&block_cells()),
        vec![
            hide("S1", 1),
            cut_step("S1", "A1:C3")?,
            paste_step("S1", "A10")?,
        ],
        &[("S1", "A1:E13")],
    );
    let beyond = Scenario::new(
        "paste_beyond_the_sheet",
        clip_sheets(&block_cells()),
        vec![copy_step("S1", "A1:C3")?, refused_paste("S1", "A1048575")?],
        &[("S1", "A1:E9")],
    );
    let found = clipboard_differences(vec![hidden_source, hidden_cut, beyond])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn copying_and_cutting_ranges_of_sheets_and_arrays_gives_what_the_oracle_gives() -> TestResult {
    let sheets_cells = [
        ("A1", formula("=SUM($S1.A2:$S3.A2)")),
        ("B1", formula("=$S2.A1+$S3.A1")),
        ("A2", number(1.0)),
    ];
    let mut copy_3d = Scenario::new(
        "copy_a_range_of_sheets",
        clip_sheets(&sheets_cells),
        vec![copy_step("S1", "A1:B1")?, paste_step("S1", "A5")?],
        &[("S1", "A1:E9")],
    );
    copy_3d.formulas = vec![("S1", "A1", "SUM(S1:S3!A2)")];
    let mut cut_3d = Scenario::new(
        "cut_a_range_of_sheets",
        clip_sheets(&sheets_cells),
        vec![cut_step("S1", "A1:B1")?, paste_step("S1", "D8")?],
        &[("S1", "A1:E9")],
    );
    cut_3d.formulas = vec![("S1", "A1", "SUM(S1:S3!A2)")];
    let mut inside_3d = Scenario::new(
        "cut_a_cell_inside_a_range_of_sheets",
        clip_sheets(&[
            ("B1", formula("=SUM($S1.A1:$S3.A1)")),
            ("C1", formula("=SUM($S2.A1:$S3.A1)")),
        ]),
        vec![cut_step("S2", "A1")?, paste_step("S2", "C1")?],
        &[("S1", "A1:E2"), ("S2", "A1:E2")],
    );
    inside_3d.formulas = vec![("S1", "B1", "SUM(S1:S3!A1)"), ("S1", "C1", "SUM(S2:S3!A1)")];
    let mut scenarios = vec![copy_3d, cut_3d, inside_3d];
    scenarios.extend(array_scenarios()?);
    let found = clipboard_differences(scenarios)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// The scenarios over an array formula in `A1:B2`: what a copy, a cut, a paste, a clear and a
/// conversion to values do when the rectangle takes it whole or cuts it.
fn array_scenarios() -> Result<Vec<Scenario>, Box<dyn std::error::Error>> {
    let array_cells = [
        ("A5", number(1.0)),
        ("A6", number(2.0)),
        ("G1", number(5.0)),
        ("G2", number(6.0)),
        ("H1", number(7.0)),
        ("H2", number(8.0)),
    ];
    let array_of = |name, steps| {
        let mut scenario =
            Scenario::new(name, clip_sheets(&array_cells), steps, &[("S1", "A1:H8")]);
        scenario.arrays = vec![("S1", "A1", "B2", "=A5:A6*2")];
        scenario.results = false;
        scenario
    };
    let copy_array = array_of(
        "copy_an_array",
        vec![copy_step("S1", "A1:B2")?, paste_step("S1", "D1")?],
    );
    let cut_array = array_of(
        "cut_an_array",
        vec![cut_step("S1", "A1:B2")?, paste_step("S1", "D1")?],
    );
    let over_part = array_of(
        "paste_over_part_of_an_array",
        vec![copy_step("S1", "G1:G2")?, paste_step("S1", "B1")?],
    );
    let cut_part = array_of(
        "cut_part_of_an_array",
        vec![
            copy_step("S1", "G1:G2")?,
            cut_step("S1", "B1:H2")?,
            paste_step("S1", "D1")?,
        ],
    );
    let clear_part = array_of("clear_part_of_an_array", vec![clear_step("S1", "B1:H2")?]);
    // A formula in the rectangle and outside the array, which is not converted either.
    let mut with_formula = array_cells.to_vec();
    with_formula.push(("H3", formula("=1+1")));
    let mut convert_part = Scenario::new(
        "convert_part_of_an_array",
        clip_sheets(&with_formula),
        vec![to_values_step("S1", "B1:H3")?],
        &[("S1", "A1:H8")],
    );
    convert_part.arrays = vec![("S1", "A1", "B2", "=A5:A6*2")];
    convert_part.results = false;
    let over_whole = array_of(
        "paste_over_a_whole_array",
        vec![copy_step("S1", "G1:H2")?, paste_step("S1", "A1")?],
    );
    let parts = [
        ("copy_the_first_cell_of_an_array", "A1"),
        ("copy_the_top_right_of_an_array", "B1"),
        ("copy_the_bottom_left_of_an_array", "A2"),
        ("copy_the_row_of_the_first_cell", "A1:B1"),
        ("copy_the_row_below_the_first_cell", "A2:B2"),
        ("copy_the_column_beside_the_first_cell", "B1:B2"),
    ];
    let mut scenarios = vec![
        copy_array,
        cut_array,
        over_part,
        cut_part,
        clear_part,
        convert_part,
        over_whole,
    ];
    for (name, range) in parts {
        scenarios.push(array_of(
            name,
            vec![copy_step("S1", range)?, paste_step("S1", "D4")?],
        ));
    }
    Ok(scenarios)
}

/// One of the two documents of a pair: its sheets, the names it defines (in the grammar of the
/// oracle) and what is read of it afterwards.
struct Book {
    sheets: Vec<SheetSpec>,
    names: Vec<(&'static str, &'static str)>,
    reads: Vec<Read>,
}

impl Book {
    fn new(
        sheets: Vec<SheetSpec>,
        names: &[(&'static str, &'static str)],
        reads: &[(&str, &str)],
    ) -> Self {
        Self {
            sheets,
            names: names.to_vec(),
            reads: reads
                .iter()
                .map(|(sheet, range)| read(sheet, range))
                .collect(),
        }
    }
}

/// Two documents open at once that share the clipboard: the steps, each for the document it acts
/// on (0 or 1), and whether the results of the formulas are compared too.
struct Pair {
    name: &'static str,
    source: Book,
    other: Book,
    steps: Vec<(u32, Clip)>,
    results: bool,
    /// Whether each document, the source and the other, is in the grammar of ODS (read back from
    /// the ODS package of its model) rather than that of XLSX.
    in_ods: [bool; 2],
}

impl Pair {
    fn new(name: &'static str, source: Book, other: Book, steps: Vec<(u32, Clip)>) -> Self {
        Self {
            name,
            source,
            other,
            steps,
            results: true,
            in_ods: [false; 2],
        }
    }
}

/// `workbook` written as an ODS package and read again, so that its formulas are in the grammar
/// of ODS.
fn through_ods(workbook: &Workbook) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_ods::write(workbook, &mut bytes)?;
    let mut read = sheetrs_ods::read(std::io::Cursor::new(bytes.into_inner()))?;
    read.mark_formulas_stale();
    calculate(&mut read);
    Ok(read)
}

/// The model of a book of a pair, with its names, calculated.
fn pair_workbook(
    name: &str,
    names: &[(&'static str, &'static str)],
    sheets: Vec<SheetSpec>,
) -> Result<(Workbook, Vec<SheetSpec>), Box<dyn std::error::Error>> {
    let case = Case {
        name: name.to_owned(),
        sheets,
        ops: Vec::new(),
        reads: Vec::new(),
    };
    let mut workbook = workbook_of(&case, &[])?;
    for (defined, expression) in names {
        workbook.define_name(name_over(defined, &to_xlsx(&expression.replace('\'', ""))));
    }
    workbook.mark_formulas_stale();
    calculate(&mut workbook);
    Ok((workbook, case.sheets))
}

/// The case of the oracle for a pair, and the models of its two documents after the steps.
fn prepare_pair(pair: Pair) -> Result<(Case, Prepared, Prepared), Box<dyn std::error::Error>> {
    let Pair {
        name,
        source,
        other,
        steps,
        results,
        in_ods,
    } = pair;
    let (mut first, source_sheets) = pair_workbook(name, &source.names, source.sheets)?;
    let (mut second, other_sheets) = pair_workbook(name, &other.names, other.sheets)?;
    if in_ods[0] {
        first = through_ods(&first)?;
    }
    if in_ods[1] {
        second = through_ods(&second)?;
    }
    let mut ops = vec![Op::AddDocument {
        sheets: other_sheets,
        reads: other.reads,
    }];
    for (defined, expression) in &source.names {
        ops.push(add_name(defined, expression, None));
    }
    ops.push(Op::UseDocument { index: 1 });
    for (defined, expression) in &other.names {
        ops.push(add_name(defined, expression, None));
    }
    ops.push(Op::RecalculateHard);
    ops.push(Op::UseDocument { index: 0 });
    ops.push(Op::RecalculateHard);
    let clipboard = Clipboard::new();
    let mut current = 0;
    for (document, step) in steps {
        if document != current {
            ops.push(Op::UseDocument { index: document });
            current = document;
        }
        ops.push(step.oracle);
        let workbook = if document == 0 {
            &mut first
        } else {
            &mut second
        };
        let outcome =
            sheetrs_ops::apply(workbook, &step.model, sheetrs_ops::Clock::Local, &clipboard);
        assert_eq!(
            outcome.is_err(),
            step.refused,
            "{name}: {:?} gave {outcome:?}",
            step.model
        );
    }
    for index in [1, 0] {
        ops.push(Op::UseDocument { index });
        ops.push(Op::RecalculateHard);
    }
    calculate(&mut first);
    calculate(&mut second);
    let case = Case {
        name: name.to_owned(),
        sheets: source_sheets,
        ops,
        reads: source.reads,
    };
    let prepared = |workbook| Prepared {
        workbook,
        has_backgrounds: false,
        results,
    };
    Ok((case, prepared(first), prepared(second)))
}

/// What differs between the oracle and the model, in the two documents of each pair.
fn pair_differences(pairs: Vec<Pair>) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let mut cases = Vec::new();
    let mut models = Vec::new();
    for pair in pairs {
        let (case, first, second) = prepare_pair(pair)?;
        cases.push(case);
        models.push((first, second));
    }
    let observed = oracle::run(&cases)?.into_observed()?;
    let reads_of = |observed: &Observed| -> Vec<(String, String)> {
        observed
            .reads
            .iter()
            .map(|read| (read.sheet.clone(), read.range.clone()))
            .collect()
    };
    let mut found = Vec::new();
    for ((observed, case), (first, second)) in observed.iter().zip(&cases).zip(&models) {
        let other = observed.other.as_deref().ok_or("no second document")?;
        for (label, observed, prepared) in [("source", observed, first), ("other", other, second)] {
            for difference in scenario_differences(observed, &reads_of(observed), prepared)? {
                found.push(format!("{} ({label}): {difference}", case.name));
            }
        }
    }
    Ok(found)
}

/// The cells of the first document of the pairs: numbers and formulas that read inside A1:C4 and
/// outside it, with the names of the block's own sheet.
fn pair_cells() -> Vec<(&'static str, CellInput)> {
    vec![
        ("A1", number(1.0)),
        ("A2", number(2.0)),
        ("B1", formula("=A1+A2")),
        ("B2", formula("=$A$1*2")),
        ("C3", formula("=Total+1")),
        ("C4", formula("=SUM(A1:A2)")),
        ("E1", formula("=A1+100")),
        ("E2", formula("=B1")),
    ]
}

fn pair_books(
    source_names: &[(&'static str, &'static str)],
    other_names: &[(&'static str, &'static str)],
) -> (Book, Book) {
    (
        Book::new(
            vec![
                sheet("S1", &pair_cells()),
                sheet("S2", &[("A1", number(10.0))]),
            ],
            source_names,
            &[("S1", "A1:F24"), ("S2", "A1:B2")],
        ),
        Book::new(
            vec![sheet(
                "S1",
                &[
                    ("A1", number(7.0)),
                    ("A9", number(99.0)),
                    ("B9", number(99.0)),
                ],
            )],
            other_names,
            &[("S1", "A1:F14")],
        ),
    )
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn copy_or_cut_into_another_document() -> TestResult {
    let total = ("Total", "$S1.$A$2");
    let steps = |first: Clip, second: Clip| -> Vec<(u32, Clip)> { vec![(0, first), (1, second)] };
    let (source, other) = pair_books(&[total], &[total]);
    let copy_over = Pair::new(
        "copy_to_another_document",
        source,
        other,
        steps(copy_step("S1", "A1:C4")?, paste_step("S1", "A10")?),
    );
    let (source, other) = pair_books(&[total], &[total]);
    let cut_over = Pair::new(
        "cut_to_another_document",
        source,
        other,
        steps(cut_step("S1", "A1:C4")?, paste_step("S1", "A10")?),
    );
    // The name of the block is the one of the other document, which has its own.
    let (source, mut other) = pair_books(&[total], &[("Total", "$S1.$A$1")]);
    other.sheets = vec![sheet(
        "S1",
        &[
            ("A1", number(7.0)),
            ("A2", number(8.0)),
            ("A9", number(99.0)),
        ],
    )];
    let own_name = Pair::new(
        "a_name_that_the_other_document_has",
        source,
        other,
        steps(copy_step("S1", "A1:C4")?, paste_step("S1", "A10")?),
    );
    // What the block reads outside it, and where the cells go in the other sheet.
    let (source, other) = pair_books(&[total], &[total]);
    let outside = Pair::new(
        "copy_what_reads_outside_the_block",
        source,
        other,
        steps(copy_step("S1", "B1:C4")?, paste_step("S1", "D10")?),
    );
    // The paste in the document the cells were cut from is a copy once they went to the other.
    let (source, other) = pair_books(&[total], &[total]);
    let back = Pair::new(
        "paste_back_in_the_source_after_a_cut_to_another_document",
        source,
        other,
        vec![
            (0, cut_step("S1", "A1:C4")?),
            (1, paste_step("S1", "A10")?),
            (0, paste_step("S1", "A20")?),
        ],
    );
    // The cut that went first to its own document is a copy of the cells as they were cut.
    let (source, other) = pair_books(&[total], &[total]);
    let after = Pair::new(
        "paste_in_another_document_after_a_cut_pasted_in_the_source",
        source,
        other,
        vec![
            (0, cut_step("S1", "A1:C4")?),
            (0, paste_step("S1", "A12")?),
            (1, paste_step("S1", "A1")?),
        ],
    );
    let found = pair_differences(vec![copy_over, cut_over, own_name, outside, back, after])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn copy_or_cut_between_documents_of_xlsx_and_ods() -> TestResult {
    let total = ("Total", "$S1.$A$2");
    let mut pairs = Vec::new();
    for (name, in_ods, cut) in [
        ("copy_from_xlsx_to_ods", [false, true], false),
        ("cut_from_xlsx_to_ods", [false, true], true),
        ("copy_from_ods_to_xlsx", [true, false], false),
        ("cut_from_ods_to_xlsx", [true, false], true),
    ] {
        let step = if cut {
            cut_step("S1", "A1:C4")?
        } else {
            copy_step("S1", "A1:C4")?
        };
        let (source, other) = pair_books(&[total], &[total]);
        let mut pair = Pair::new(
            name,
            source,
            other,
            vec![(0, step), (1, paste_step("S1", "A10")?)],
        );
        pair.in_ods = in_ods;
        pairs.push(pair);
    }
    let found = pair_differences(pairs)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn block_sheet_name_becomes_paste_sheet() -> TestResult {
    let cells = [
        ("A1", number(1.0)),
        ("A2", formula("=$S1.$A$1")),
        ("B2", formula("=SUM($S1.A1:B1)")),
        ("B1", number(2.0)),
    ];
    let source = Book::new(vec![sheet("S1", &cells)], &[], &[("S1", "A1:C3")]);
    let other = Book::new(
        vec![sheet("X1", &[("A12", number(5.0))])],
        &[],
        &[("X1", "A1:D14")],
    );
    let pair = Pair::new(
        "a_sheet_of_the_block_in_the_other_document",
        source,
        other,
        vec![
            (0, copy_step("S1", "A1:B2")?),
            (1, paste_step("X1", "A10")?),
        ],
    );
    let found = pair_differences(vec![pair])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn references_with_one_absolute_axis_follow_the_block_in_another_document() -> TestResult {
    let cells = [
        ("A1", number(1.0)),
        ("B1", number(2.0)),
        ("A2", number(3.0)),
        ("B2", number(4.0)),
        ("C1", formula("=SUM($A1:B2)")),
        ("C2", formula("=$A1+B$1+A$2")),
    ];
    let source = Book::new(vec![sheet("S1", &cells)], &[], &[("S1", "A1:E6")]);
    let other = Book::new(
        vec![sheet("S1", &[("A9", number(5.0))])],
        &[],
        &[("S1", "A1:H12")],
    );
    let copy_over = Pair::new(
        "copy_with_one_absolute_axis_to_another_document",
        source,
        other,
        vec![(0, copy_step("S1", "A1:C2")?), (1, paste_step("S1", "E5")?)],
    );
    let source = Book::new(vec![sheet("S1", &cells)], &[], &[("S1", "A1:E6")]);
    let other = Book::new(
        vec![sheet("S1", &[("A9", number(5.0))])],
        &[],
        &[("S1", "A1:H12")],
    );
    let cut_over = Pair::new(
        "cut_with_one_absolute_axis_to_another_document",
        source,
        other,
        vec![(0, cut_step("S1", "A1:C2")?), (1, paste_step("S1", "E5")?)],
    );
    let found = pair_differences(vec![copy_over, cut_over])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// What the other document holds after the steps of `pair`, for what the model refuses.
fn observed_other(pair: Pair) -> Result<Observed, Box<dyn std::error::Error>> {
    let (case, ..) = prepare_pair(pair)?;
    let mut observed = oracle::run(&[case])?.into_observed()?;
    let first = observed.pop().ok_or("no case observed")?;
    Ok(*first.other.ok_or("no second document")?)
}

fn formula_in(observed: &Observed, address: &str) -> Option<String> {
    let read = observed.reads.first()?;
    let (from, _) = read
        .range
        .split_once(':')
        .unwrap_or((&read.range, &read.range));
    let (from, target) = (at(from).ok()?, at(address).ok()?);
    let row = usize::try_from(target.row.checked_sub(from.row)?).ok()?;
    let col = usize::try_from(target.col.checked_sub(from.col)?).ok()?;
    formula_of(read.cells.get(row)?.get(col)?).cloned()
}

/// Two books for a paste in another document: the source reads from `cells` and the other has
/// nothing where the block lands.
fn books_for_another_document(
    cells: &[(&str, CellInput)],
    names: &[(&'static str, &'static str)],
) -> (Book, Book) {
    let reads = [("S1", "A1:E14")];
    (
        Book::new(
            vec![sheet("S1", cells), sheet("S2", &[("A1", number(10.0))])],
            names,
            &reads,
        ),
        Book::new(
            vec![sheet("S1", &[]), sheet("S2", &[("A10", number(55.0))])],
            &[],
            &reads,
        ),
    )
}

fn copy_and_paste_refused_by_the_office(
    range: &str,
) -> Result<Vec<(u32, Clip)>, Box<dyn std::error::Error>> {
    Ok(vec![
        (0, copy_step("S1", range)?),
        (
            1,
            Clip {
                refused: true,
                ..paste_step("S1", "A10")?
            },
        ),
    ])
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_reference_to_another_sheet_is_a_reference_to_a_document_without_a_name() -> TestResult {
    // A reference that names another sheet, or its own sheet outside the block, is written as a
    // reference to a document that has no name, whatever sheets the other document has.
    let (source, other) = books_for_another_document(
        &[("A1", formula("=$S2.A1")), ("B1", formula("=$S1.A5"))],
        &[],
    );
    let other_sheet = observed_other(Pair::new(
        "a_formula_that_reads_another_sheet",
        source,
        other,
        copy_and_paste_refused_by_the_office("A1:B1")?,
    ))?;
    assert_eq!(
        formula_in(&other_sheet, "A10").as_deref(),
        Some("=''#$'S2'.A10")
    );
    assert_eq!(
        formula_in(&other_sheet, "B10").as_deref(),
        Some("=''#$'S1'.A14")
    );
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_formula_that_reads_a_name_that_the_other_document_lacks_keeps_the_name() -> TestResult {
    let (source, other) = books_for_another_document(
        &[("A1", number(1.0)), ("B1", formula("=Total+1"))],
        &[("Total", "$S1.$A$1")],
    );
    let missing = observed_other(Pair::new(
        "a_name_that_the_other_document_lacks",
        source,
        other,
        copy_and_paste_refused_by_the_office("A1:B1")?,
    ))?;
    assert_eq!(formula_in(&missing, "B10").as_deref(), Some("=Total+1"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_name_that_the_other_document_lacks_is_defined_there_over_the_cells_of_the_block() -> TestResult
{
    let (source, other) = books_for_another_document(
        &[("A1", number(1.0)), ("B1", formula("=Total+1"))],
        &[("Total", "$S1.$A$1")],
    );
    let missing = observed_other(Pair::new(
        "a_name_that_the_other_document_lacks_defined",
        source,
        other,
        copy_and_paste_refused_by_the_office("A1:B1")?,
    ))?;
    assert_eq!(
        missing
            .named_ranges
            .iter()
            .map(|name| (name.name.as_str(), name.content.as_str()))
            .collect::<Vec<_>>(),
        [("Total", "$'S1'.$A$10")]
    );
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn styles_are_carried_to_another_document_as_the_oracle_carries_them() -> TestResult {
    let source = Book::new(
        vec![sheet("S1", &[("A1", number(1.0)), ("B1", number(2.0))])],
        &[],
        &[("S1", "A1:B1")],
    );
    let other = Book::new(vec![sheet("S1", &[])], &[], &[("S1", "A1:B1")]);
    let mut pair = Pair::new(
        "styles_to_the_other_document",
        source,
        other,
        vec![
            (0, copy_step("S1", "A1:B1")?),
            (1, paste_step("S1", "A10")?),
        ],
    );
    pair.results = false;
    let (mut case, ..) = prepare_pair(pair)?;
    case.ops.insert(
        1,
        Op::SetBackground {
            sheet: "S1".to_owned(),
            range: "A1".to_owned(),
            color: 255,
        },
    );
    let observed = oracle::run(&[case])?.into_observed()?;
    let other = observed
        .first()
        .and_then(|case| case.other.as_deref())
        .ok_or("no second document")?;
    assert_eq!(
        other.backgrounds,
        [BackgroundState {
            sheet: "S1".to_owned(),
            cell: "A10".to_owned(),
            color: 255,
        }]
    );
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_model_does_not_carry_the_style_to_another_document() -> TestResult {
    // The model does not write the style in the other document (an open defect of `docs/specs/ops/clipboard.md`): this
    // fails when it does, which is when the defect is closed and the oracle's background is the one to compare with.
    let mut source = Workbook::new();
    let mut builder = source.sheet_builder("S1");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(1.0),
            formula: None,
            stale: false,
        },
    )?;
    builder.set_cell_style(CellPos { row: 0, col: 0 }, 7);
    builder.finish();
    let mut receiver = Workbook::new();
    receiver.sheet_builder("S1").finish();
    let clipboard = Clipboard::new();
    sheetrs_ops::apply(
        &mut source,
        &copy_step("S1", "A1:B1")?.model,
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    sheetrs_ops::apply(
        &mut receiver,
        &paste_step("S1", "A10")?.model,
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    let carried = receiver
        .sheet("S1")
        .map_or(0, |view| view.styled_cells().count());
    assert_eq!(
        carried, 0,
        "the model writes the style in the other document now"
    );
    Ok(())
}

fn rename_sheet_op(sheet: &str, name: &str) -> Op {
    Op::RenameSheet {
        sheet: sheet.to_owned(),
        name: name.to_owned(),
    }
}

fn rename_sheet_operation(sheet: &str, name: &str) -> Operation {
    Operation::RenameSheet {
        sheet: sheet.to_owned(),
        name: name.to_owned(),
    }
}

fn rename_name_op(name: &str, sheet: Option<&str>, new_name: &str) -> Op {
    Op::RenameName {
        name: name.to_owned(),
        new_name: new_name.to_owned(),
        sheet: sheet.map(str::to_owned),
    }
}

fn rename_name_operation(name: &str, sheet: Option<&str>, new_name: &str) -> Operation {
    Operation::RenameName {
        target: sheetrs_ops::NameRef {
            name: name.to_owned(),
            sheet: sheet.map(str::to_owned),
        },
        new_name: new_name.to_owned(),
    }
}

fn renaming_sheets() -> Vec<SheetSpec> {
    vec![
        sheet(
            "S1",
            &[
                ("A1", CellInput::Number(1.0)),
                ("A2", CellInput::Number(2.0)),
                ("B1", CellInput::Number(5.0)),
            ],
        ),
        sheet(
            "S2",
            &[
                ("A1", formula("=$S1.A1+1")),
                ("B1", formula("=SUM($S1.A1:B2)")),
                ("C1", formula("=$S1.A1&\"S1\"")),
                ("D1", formula("=$S3.A1+$S1.A1")),
                ("E1", formula("=G+L+M")),
                ("F1", formula("=SUM($S1.A1:$S3.A1)")),
            ],
        ),
        sheet(
            "S3",
            &[("A1", formula("=$S1.A1*2")), ("B1", formula("=$S2.A1"))],
        ),
    ]
}

type RenameOutcome = (Vec<String>, Vec<NamedRangeState>, Workbook);

/// The differences with the oracle after the first sheet is renamed to `new_name`, the names that
/// the oracle has, and the workbook of the model.
fn renamed_sheet_against_the_oracle(
    new_name: &str,
) -> Result<RenameOutcome, Box<dyn std::error::Error>> {
    let case = Case {
        name: format!("rename_sheet {new_name}"),
        sheets: renaming_sheets(),
        ops: vec![
            add_name("G", "$S1.$A$1:$A$2", None),
            add_name("L", "$S1.$B$1", Some("S1")),
            add_name("M", "$S1.$B$1", Some("S2")),
            rename_sheet_op("S1", new_name),
            Op::Recalculate,
        ],
        reads: vec![read("S2", "A1:F1"), read("S3", "A1:B1")],
    };
    let (found, names, workbook) = compare(
        case,
        |workbook| {
            // The range of sheets is written as XLSX writes it, which the case cannot say.
            workbook
                .set_formula_text(1, at("F1").expect("an address"), "SUM(S1:S3!A1)", false)
                .expect("the sheet is there");
            define(workbook, "G", None, "S1!$A$1:$A$2");
            define(workbook, "L", Some(0), "S1!$B$1");
            define(workbook, "M", Some(1), "S1!$B$1");
        },
        &[rename_sheet_operation("S1", new_name)],
        |_| {},
        &[],
        false,
    )?;
    Ok((found, names, workbook))
}

const RENAMES_OF_THE_FIRST_SHEET: [&str; 4] = ["Renamed", "O'Brien", "My Sheet", "s1"];

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn renaming_a_sheet_rewrites_the_references_as_the_oracle_does() -> TestResult {
    for new_name in RENAMES_OF_THE_FIRST_SHEET {
        let (found, _, _) = renamed_sheet_against_the_oracle(new_name)?;
        assert!(found.is_empty(), "{new_name}\n{}", found.join("\n"));
    }
    Ok(())
}

/// The sheets, the formulas of their cells and the names of the ODS package at `path`.
fn ods_texts(path: &std::path::Path) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let workbook = sheetrs_ods::read(std::io::BufReader::new(std::fs::File::open(path)?))?;
    let mut texts = Vec::new();
    for sheet in workbook.sheets() {
        texts.push(format!("sheet {}", sheet.name()));
        for (pos, cell) in sheet.cells() {
            if let Some(formula) = cell.formula {
                texts.push(format!("{}!{pos:?} {formula:?}", sheet.name()));
            }
        }
    }
    // The office writes the names in an order of its own.
    let mut names: Vec<String> = workbook
        .names()
        .iter()
        .map(|name| format!("name {name:?}"))
        .collect();
    names.sort();
    texts.extend(names);
    Ok(texts)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn an_ods_written_after_a_sheet_rename_reads_as_the_one_of_the_oracle() -> TestResult {
    let dir = std::path::Path::new(env!("CARGO_TARGET_TMPDIR"));
    for (index, new_name) in RENAMES_OF_THE_FIRST_SHEET.into_iter().enumerate() {
        let path = |kind: &str| dir.join(format!("rename_ods_{index}_{kind}.ods"));
        let save = |kind: &str| Op::SaveAs {
            format: sheetrs_testkit::case::Format::Ods,
            path: path(kind).display().to_string(),
            filter_options: None,
        };
        let case = Case {
            name: format!("rename_ods {new_name}"),
            sheets: renaming_sheets(),
            ops: vec![
                add_name("G", "$S1.$A$1:$A$2", None),
                add_name("L", "$S1.$B$1", Some("S1")),
                add_name("M", "$S1.$B$1", Some("S2")),
                add_name("Columns", "$S1.$A:$A", None),
                add_name("Rows", "$S1.$1:$2", None),
                add_name("Relative", "S1.$A$1", None),
                add_name("NoSheet", "$A$1", None),
                save("before"),
                rename_sheet_op("S1", new_name),
                Op::Recalculate,
                save("oracle"),
            ],
            reads: vec![read("S2", "A1:F1")],
        };
        oracle::run(&[case])?.into_observed()?;
        let mut workbook = sheetrs_ods::read(std::io::BufReader::new(std::fs::File::open(path(
            "before",
        ))?))?;
        apply(&mut workbook, &rename_sheet_operation("S1", new_name))?;
        sheetrs_ods::write(&workbook, std::fs::File::create(path("model"))?)?;
        assert_eq!(
            ods_texts(&path("model"))?,
            ods_texts(&path("oracle"))?,
            "{new_name}"
        );
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_renamed_sheet_has_the_new_name() -> TestResult {
    for new_name in RENAMES_OF_THE_FIRST_SHEET {
        let (_, _, workbook) = renamed_sheet_against_the_oracle(new_name)?;
        assert_eq!(sheet_names_of(&workbook)[0], new_name);
    }
    Ok(())
}

/// The grammar of the names of the oracle is read only for a name that needs no quotes.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn renaming_a_sheet_rewrites_the_names_as_the_oracle_does() -> TestResult {
    let (_, names, workbook) = renamed_sheet_against_the_oracle("Renamed")?;
    assert_eq!(names_of_model(&workbook), names_of_oracle(&names));
    Ok(())
}

/// The cells of `reads` that differ between the oracle and the model, which compares formulas and
/// results.
fn read_differences(
    observed: &Observed,
    workbook: &Workbook,
    reads: &[(&str, &str)],
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let mut found = Vec::new();
    for (read, (sheet_name, range)) in observed.reads.iter().zip(reads) {
        let (from, _) = range.split_once(':').unwrap_or((range, range));
        let from = at(from)?;
        for (row_offset, line) in read.cells.iter().enumerate() {
            for (col_offset, oracle_cell) in line.iter().enumerate() {
                let pos = CellPos {
                    row: from.row + u32::try_from(row_offset)?,
                    col: from.col + u32::try_from(col_offset)?,
                };
                let ours = shown(workbook, sheet_name, pos);
                let same = match (formula_of(oracle_cell), formula_of(&ours)) {
                    (Some(a), Some(b)) => {
                        normalized(a) == normalized(b) && values_match(oracle_cell, &ours)
                    }
                    (None, None) => values_match(oracle_cell, &ours),
                    _ => false,
                };
                if !same {
                    found.push(format!(
                        "{sheet_name}!{pos:?}: oracle {oracle_cell:?}, ours {ours:?}"
                    ));
                }
            }
        }
    }
    Ok(found)
}

/// Writes `workbook` as XLSX with its cached results, opens it in the oracle, which applies
/// `ops`, and reads the same file in the model, which applies `operations` and calculates what
/// is stale. Returns the cells of `reads` that differ and the names of the oracle and the model.
fn opened_differences(
    name: &str,
    workbook: &Workbook,
    ops: Vec<Op>,
    operations: &[Operation],
    reads: &[(&str, &str)],
) -> Result<(Vec<String>, Vec<String>), Box<dyn std::error::Error>> {
    let path = format!("{}/{name}.xlsx", env!("CARGO_TARGET_TMPDIR"));
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(workbook, &mut bytes)?;
    std::fs::write(&path, bytes.get_ref())?;
    let mut all = vec![Op::Open { path, filter: None }];
    all.extend(ops);
    let case = Case {
        name: name.to_owned(),
        sheets: vec![sheet("Dummy", &[])],
        ops: all,
        reads: reads
            .iter()
            .map(|(sheet, range)| read(sheet, range))
            .collect(),
    };
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    bytes.set_position(0);
    let mut model = sheetrs_xlsx::read(bytes)?;
    for operation in operations {
        apply(&mut model, operation)?;
    }
    calculate(&mut model);
    let mut found = read_differences(&observed, &model, reads)?;
    let ours: Vec<String> = names_of_model(&model)
        .into_iter()
        .map(|(scope, name, expression)| format!("{scope}|{name}|{expression}"))
        .collect();
    let theirs: Vec<String> = names_of_oracle(&observed.named_ranges)
        .into_iter()
        .map(|(scope, name, expression)| format!("{scope}|{name}|{expression}"))
        .collect();
    if ours != theirs {
        found.push(format!("names: oracle {theirs:?}, ours {ours:?}"));
    }
    Ok((found, ours))
}

/// A workbook with results that its formulas would not give, so that a formula that is calculated
/// again shows. `names` are (name, scope, expression).
fn stale_book(
    sheets: Vec<SheetSpec>,
    values: &[(&str, &str, f64)],
    names: &[(&str, Option<usize>, &str)],
) -> Result<Workbook, Box<dyn std::error::Error>> {
    let case = Case {
        name: "stale".to_owned(),
        sheets,
        ops: Vec::new(),
        reads: Vec::new(),
    };
    let mut workbook = workbook_of(&case, values)?;
    for (name, scope, expression) in names {
        define(&mut workbook, name, *scope, expression);
    }
    Ok(workbook)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn renaming_sheet_recalculates_nothing() -> TestResult {
    let sheets = vec![
        sheet("S1", &[("A1", CellInput::Number(1.0))]),
        sheet(
            "S2",
            &[
                ("A1", formula("=$S1.A1")),
                ("B1", formula("=$S3.A1")),
                ("C1", formula("=1+1")),
                ("D1", formula("=$S2.A1+1")),
            ],
        ),
        sheet(
            "S3",
            &[("A1", formula("=1+1")), ("B1", formula("=$S1.A1+$S2.A1"))],
        ),
    ];
    let book = stale_book(
        sheets,
        &[
            ("S2", "A1", 999.0),
            ("S2", "B1", 888.0),
            ("S2", "C1", 777.0),
            ("S2", "D1", 666.0),
            ("S3", "A1", 555.0),
            ("S3", "B1", 444.0),
        ],
        &[],
    )?;
    let (found, _) = opened_differences(
        "rename_sheet_stale",
        &book,
        vec![rename_sheet_op("S1", "R")],
        &[rename_sheet_operation("S1", "R")],
        &[("S2", "A1:D1"), ("S3", "A1:B1")],
    )?;
    assert!(found.is_empty(), "{}", found.join("\n"));
    Ok(())
}

fn three_empty_sheets() -> Vec<SheetSpec> {
    vec![sheet("S1", &[]), sheet("S2", &[]), sheet("S3", &[])]
}

fn model_of_three_empty_sheets() -> Result<Workbook, Box<dyn std::error::Error>> {
    workbook_of(
        &Case {
            name: String::new(),
            sheets: three_empty_sheets(),
            ops: Vec::new(),
            reads: Vec::new(),
        },
        &[],
    )
}

/// The names that the oracle leaves alone when a sheet is renamed to them.
const REFUSED_RENAMES: [&str; 11] = [
    "", "s2", "a/b", "a[b", "a]b", "a:b", "a?b", "a*b", "a\\b", "'q", "q'",
];

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_oracle_leaves_alone_a_sheet_rename_that_is_not_taken() -> TestResult {
    let cases: Vec<Case> = REFUSED_RENAMES
        .iter()
        .map(|name| Case {
            name: format!("refused {name:?}"),
            sheets: three_empty_sheets(),
            ops: vec![rename_sheet_op("S1", name)],
            reads: Vec::new(),
        })
        .collect();
    let observed = oracle::run(&cases)?.into_observed()?;
    for (name, case) in REFUSED_RENAMES.iter().zip(&observed) {
        let kept: Vec<&str> = case
            .sheets
            .iter()
            .map(|state| state.name.as_str())
            .collect();
        assert_eq!(kept, ["S1", "S2", "S3"], "{name:?}");
    }
    Ok(())
}

#[test]
fn a_sheet_rename_that_the_oracle_leaves_alone_is_left_alone_by_the_model() -> TestResult {
    for name in REFUSED_RENAMES {
        let mut workbook = model_of_three_empty_sheets()?;
        let result = apply(&mut workbook, &rename_sheet_operation("S1", name));
        assert!(result.is_ok(), "{name:?}: {result:?}");
    }
    Ok(())
}

#[test]
fn a_refused_sheet_rename_changes_nothing() -> TestResult {
    for name in REFUSED_RENAMES {
        let mut workbook = model_of_three_empty_sheets()?;
        let before = workbook.fingerprint();
        let _ = apply(&mut workbook, &rename_sheet_operation("S1", name));
        assert_eq!(workbook.fingerprint(), before, "{name:?}");
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn renaming_a_sheet_that_is_not_there_is_an_error_in_the_oracle() -> TestResult {
    let missing = Case {
        name: "missing".to_owned(),
        sheets: three_empty_sheets(),
        ops: vec![rename_sheet_op("Nope", "x")],
        reads: Vec::new(),
    };
    assert!(oracle::run(&[missing])?.into_observed().is_err());
    Ok(())
}

/// The names that the oracle accepts when a sheet is renamed to them.
const ACCEPTED_RENAMES: [&str; 5] = [
    "s1",
    "O'Brien",
    " x ",
    "a#b",
    "xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx",
];

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_sheet_rename_that_the_model_accepts_is_accepted_by_the_oracle() -> TestResult {
    let cases: Vec<Case> = ACCEPTED_RENAMES
        .iter()
        .map(|name| Case {
            name: format!("accepted {name:?}"),
            sheets: three_empty_sheets(),
            ops: vec![rename_sheet_op("S1", name)],
            reads: Vec::new(),
        })
        .collect();
    for (name, case) in ACCEPTED_RENAMES
        .iter()
        .zip(oracle::run(&cases)?.into_observed()?)
    {
        assert_eq!(case.sheets[0].name, *name);
    }
    Ok(())
}

#[test]
fn a_sheet_rename_that_the_oracle_accepts_is_accepted_by_the_model() -> TestResult {
    for name in ACCEPTED_RENAMES {
        let mut workbook = model_of_three_empty_sheets()?;
        apply(&mut workbook, &rename_sheet_operation("S1", name))?;
        assert_eq!(sheet_names_of(&workbook)[0], name);
    }
    Ok(())
}

/// The cells and names of the tests that rename a name: formulas that read names, with results
/// that their formulas would not give, and names that read other names.
fn name_book() -> Result<Workbook, Box<dyn std::error::Error>> {
    let sheets = vec![
        sheet(
            "S1",
            &[
                ("A1", CellInput::Number(1.0)),
                ("B1", CellInput::Number(5.0)),
                ("C1", CellInput::Number(7.0)),
                ("D1", formula("=G")),
                ("E1", formula("=L")),
                ("F1", formula("=GN")),
            ],
        ),
        sheet(
            "S2",
            &[
                ("A1", formula("=G")),
                ("B1", formula("=L")),
                ("C1", formula("=M")),
                ("D1", formula("=GN")),
                ("F1", formula("=1+1")),
                ("G1", formula("=G+1")),
            ],
        ),
    ];
    stale_book(
        sheets,
        &[
            ("S1", "D1", 901.0),
            ("S1", "E1", 902.0),
            ("S1", "F1", 903.0),
            ("S2", "A1", 911.0),
            ("S2", "B1", 912.0),
            ("S2", "C1", 913.0),
            ("S2", "D1", 914.0),
            ("S2", "F1", 916.0),
            ("S2", "G1", 917.0),
        ],
        &[
            ("G", None, "S1!$A$1"),
            ("GN", None, "G+1"),
            ("L", None, "S1!$C$1"),
            ("L", Some(0), "S1!$B$1"),
            ("M", Some(1), "S2!$A$1"),
        ],
    )
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn renaming_name_keeps_formula_text() -> TestResult {
    let scenarios: [(&str, &str, Option<&str>, &str); 5] = [
        ("global", "G", None, "H"),
        ("local", "L", Some("S1"), "K"),
        ("global_with_a_local", "L", None, "K"),
        ("read_by_a_name", "GN", None, "GM"),
        ("case", "G", None, "g"),
    ];
    for (label, name, scope, new_name) in scenarios {
        let (found, _) = opened_differences(
            &format!("rename_name_{label}"),
            &name_book()?,
            vec![rename_name_op(name, scope, new_name)],
            &[rename_name_operation(name, scope, new_name)],
            &[("S1", "D1:F1"), ("S2", "A1:G1")],
        )?;
        assert!(found.is_empty(), "{label}\n{}", found.join("\n"));
    }
    Ok(())
}

fn rename_of_a_name_that_names_are_reading(label: &str, scope: Option<&str>) -> TestResult {
    let names = [
        ("L", None, "S1!$C$1"),
        ("L", Some(0), "S1!$B$1"),
        ("LLX", Some(0), "L*2"),
        ("LG", None, "L*3"),
        ("LTX", Some(1), "L*4"),
        ("LH", Some(2), "L*5"),
    ];
    let book = stale_book(
        vec![sheet("S1", &[]), sheet("S2", &[]), sheet("S3", &[])],
        &[],
        &names,
    )?;
    let (found, _) = opened_differences(
        &format!("rename_name_binding_{label}"),
        &book,
        vec![rename_name_op("L", scope, "K")],
        &[rename_name_operation("L", scope, "K")],
        &[],
    )?;
    assert!(found.is_empty(), "{label}\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_names_that_read_a_renamed_local_name_follow_it_as_in_the_oracle() -> TestResult {
    rename_of_a_name_that_names_are_reading("local", Some("S1"))
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_names_that_read_a_renamed_global_name_follow_it_as_in_the_oracle() -> TestResult {
    rename_of_a_name_that_names_are_reading("global", None)
}

fn one_sheet_with_a_number() -> Vec<SheetSpec> {
    vec![sheet("S1", &[("A1", CellInput::Number(1.0))])]
}

/// The operations that define the names `G` and `N`.
fn define_g_and_n() -> Vec<Op> {
    vec![
        add_name("G", "$S1.$A$1", None),
        add_name("N", "$S1.$A$1+1", None),
    ]
}

/// The oracle renames `G` to each of `new_names`, which the model refuses with `refusal` and keeps both names.
fn name_renames_that_the_oracle_accepts(
    new_names: &[&str],
    replaces_the_name_there: bool,
) -> TestResult {
    let cases: Vec<Case> = new_names
        .iter()
        .map(|new_name| {
            let mut ops = define_g_and_n();
            ops.push(rename_name_op("G", None, new_name));
            Case {
                name: format!("accepted {new_name:?}"),
                sheets: one_sheet_with_a_number(),
                ops,
                reads: Vec::new(),
            }
        })
        .collect();
    let observed = oracle::run(&cases)?.into_observed()?;
    for (new_name, case) in new_names.iter().zip(&observed) {
        let names: Vec<&str> = case
            .named_ranges
            .iter()
            .map(|state| state.name.as_str())
            .collect();
        assert!(names.contains(new_name), "{new_name:?}: {names:?}");
        assert!(!names.contains(&"G"), "{new_name:?}");
        if replaces_the_name_there {
            assert_eq!(names.len(), 1, "the name that was there is replaced");
        }
        let mut workbook = workbook_of(
            &Case {
                name: String::new(),
                sheets: one_sheet_with_a_number(),
                ops: Vec::new(),
                reads: Vec::new(),
            },
            &[],
        )?;
        define(&mut workbook, "G", None, "S1!$A$1");
        define(&mut workbook, "N", None, "S1!$A$1+1");
        apply(&mut workbook, &rename_name_operation("G", None, new_name))?;
        let mut ours: Vec<&str> = workbook
            .names()
            .iter()
            .map(|name| name.name.as_str())
            .collect();
        let mut theirs = names.clone();
        ours.sort_unstable();
        theirs.sort_unstable();
        assert_eq!(ours, theirs, "{new_name:?}");
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_name_renamed_as_one_that_is_there_replaces_it_as_in_the_oracle() -> TestResult {
    name_renames_that_the_oracle_accepts(&["N", "n"], true)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_name_takes_a_name_that_add_name_refuses_as_in_the_oracle() -> TestResult {
    name_renames_that_the_oracle_accepts(&["1x", "a b", "A1", ""], false)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn renaming_a_name_that_is_not_there_is_an_error_in_the_oracle() -> TestResult {
    let mut ops = define_g_and_n();
    ops.push(rename_name_op("Nope", None, "X"));
    let missing = Case {
        name: "missing".to_owned(),
        sheets: one_sheet_with_a_number(),
        ops,
        reads: Vec::new(),
    };
    assert!(oracle::run(&[missing])?.into_observed().is_err());
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn copied_block_follows_sheet_rename() -> TestResult {
    let sheets = || {
        vec![
            sheet(
                "S1",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("A2", CellInput::Number(2.0)),
                    ("B1", formula("=A1+$S2.A1")),
                    ("B2", formula("=$S3.A1")),
                ],
            ),
            sheet(
                "S2",
                &[
                    ("A1", formula("=$S1.A1")),
                    ("A2", formula("=$S1.A2*$S3.A1")),
                    ("B1", CellInput::Number(3.0)),
                ],
            ),
            sheet(
                "S3",
                &[
                    ("A1", formula("=$S2.A1+$S1.A2")),
                    ("B1", CellInput::Number(7.0)),
                ],
            ),
        ]
    };
    let reads = || {
        vec![
            read("R1", "A1:D2"),
            read("R2", "A1:C2"),
            read("S3", "A1:B1"),
        ]
    };
    let scenarios: [(&str, Vec<Op>, Vec<Operation>); 2] = [
        (
            "cut",
            vec![
                Op::Cut {
                    sheet: "S1".to_owned(),
                    range: "A1:A2".to_owned(),
                },
                rename_sheet_op("S2", "R2"),
                rename_sheet_op("S1", "R1"),
                Op::Paste {
                    sheet: "R1".to_owned(),
                    cell: "C1".to_owned(),
                },
            ],
            vec![
                Operation::Cut {
                    target: (cells_ref("S1", "A1", "A2")?).into(),
                },
                rename_sheet_operation("S2", "R2"),
                rename_sheet_operation("S1", "R1"),
                Operation::Paste {
                    target: (cells_ref("R1", "C1", "C1")?).into(),
                },
            ],
        ),
        (
            "copy",
            vec![
                Op::Copy {
                    sheet: "S1".to_owned(),
                    range: "B1:B2".to_owned(),
                },
                rename_sheet_op("S2", "R2"),
                rename_sheet_op("S1", "R1"),
                Op::Paste {
                    sheet: "R1".to_owned(),
                    cell: "D1".to_owned(),
                },
            ],
            vec![
                Operation::Copy {
                    target: (cells_ref("S1", "B1", "B2")?).into(),
                },
                rename_sheet_operation("S2", "R2"),
                rename_sheet_operation("S1", "R1"),
                Operation::Paste {
                    target: (cells_ref("R1", "D1", "D1")?).into(),
                },
            ],
        ),
    ];
    for (label, ops, operations) in scenarios {
        let case = Case {
            name: format!("rename_between_{label}"),
            sheets: sheets(),
            ops,
            reads: reads(),
        };
        let found = differences(case, &operations, &[])?;
        assert!(found.is_empty(), "{label}\n{}", found.join("\n"));
    }
    Ok(())
}

/// A change of the rows or columns of the sheet `S1` for the oracle and for the model.
fn lines_step(
    inserting: bool,
    columns: bool,
    span: &str,
) -> Result<(Op, Operation), Box<dyn std::error::Error>> {
    let sheet = "S1".to_owned();
    let (span_text, target) = (span.to_owned(), clip_reference("S1", span)?.into());
    let op = match (inserting, columns) {
        (true, false) => Op::AddRows {
            sheet,
            rows: span_text,
        },
        (true, true) => Op::AddColumns {
            sheet,
            columns: span_text,
        },
        (false, false) => Op::DeleteRows {
            sheet,
            rows: span_text,
        },
        (false, true) => Op::DeleteColumns {
            sheet,
            columns: span_text,
        },
    };
    let operation = if inserting {
        Operation::Insert { target }
    } else {
        Operation::Delete { target }
    };
    Ok((op, operation))
}

/// The steps of a copy or a cut of `A1:B2`, a change in between and a paste at `A10`.
fn clip_between(
    cutting: bool,
    between: (Op, Operation),
) -> Result<(Vec<Op>, Vec<Operation>), Box<dyn std::error::Error>> {
    let step = if cutting {
        cut_step("S1", "A1:B2")?
    } else {
        copy_step("S1", "A1:B2")?
    };
    let paste = paste_step("S1", "A10")?;
    Ok((
        vec![step.oracle, between.0, paste.oracle],
        vec![step.model, between.1, paste.model],
    ))
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn lines_changed_between_a_clip_and_its_paste() -> TestResult {
    let sheets = || {
        vec![
            sheet(
                "S1",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("B1", CellInput::Number(2.0)),
                    ("A2", CellInput::Number(3.0)),
                    ("B2", formula("=A1+A2")),
                    ("D1", formula("=A1*10")),
                    ("C6", formula("=B2+1")),
                ],
            ),
            sheet("S2", &[("A1", formula("=$S1.A1+1"))]),
        ]
    };
    let mut scenarios = Vec::new();
    for (label, cutting, inserting, columns, span) in [
        ("copy_insert_above", false, true, false, "1"),
        ("cut_insert_above", true, true, false, "1"),
        ("cut_insert_inside", true, true, false, "2"),
        ("cut_delete_above", true, false, false, "5"),
        ("cut_delete_the_source", true, false, false, "1:2"),
        ("copy_delete_the_source", false, false, false, "1:2"),
        ("cut_delete_one_source_row", true, false, false, "2"),
        ("cut_insert_columns_before", true, true, true, "A"),
        ("cut_insert_columns_inside", true, true, true, "B"),
        ("cut_delete_columns_after", true, false, true, "E"),
        ("cut_delete_the_source_columns", true, false, true, "A:B"),
    ] {
        let (ops, operations) = clip_between(cutting, lines_step(inserting, columns, span)?)?;
        scenarios.push((label, ops, operations));
    }
    for (label, cutting) in [("cut_move_sheet", true), ("copy_move_sheet", false)] {
        let moved = (
            Op::MoveSheet {
                sheet: "S1".to_owned(),
                position: 1,
            },
            Operation::MoveSheet {
                sheet: "S1".to_owned(),
                position: 1,
            },
        );
        let (ops, operations) = clip_between(cutting, moved)?;
        scenarios.push((label, ops, operations));
    }
    let mut all = Vec::new();
    for (label, ops, operations) in scenarios {
        let case = Case {
            name: format!("lines_between_{label}"),
            sheets: sheets(),
            ops,
            reads: vec![read("S1", "A1:F14"), read("S2", "A1:A2")],
        };
        let found = differences(case, &operations, &[])?;
        all.extend(found.iter().map(|line| format!("{label}: {line}")));
    }
    assert!(all.is_empty(), "\n{}", all.join("\n"));
    Ok(())
}

fn cells_ref(
    sheet: &str,
    first: &str,
    last: &str,
) -> Result<sheetrs_ops::Reference, Box<dyn std::error::Error>> {
    Ok(sheetrs_ops::CellsRef {
        sheet: sheet.to_owned(),
        first: at(first)?,
        last: at(last)?,
    }
    .into())
}

fn indirect_sheets() -> Vec<SheetSpec> {
    vec![
        sheet("S1", &[("A1", CellInput::Number(1.0))]),
        sheet("S2", &[("A1", formula("=INDIRECT(\"S1.A1\")"))]),
    ]
}

fn indirect_cell_of_the_oracle_after_a_rename() -> Result<CellValue, Box<dyn std::error::Error>> {
    let case = Case {
        name: "rename_sheet_indirect".to_owned(),
        sheets: indirect_sheets(),
        ops: vec![rename_sheet_op("S1", "R"), Op::Recalculate],
        reads: vec![read("S2", "A1")],
    };
    let observed = oracle::run(&[case])?.into_observed()?;
    Ok(observed[0].reads[0].cells[0][0].clone())
}

fn indirect_cell_of_the_model_after_a_rename() -> Result<CellValue, Box<dyn std::error::Error>> {
    let mut workbook = workbook_of(
        &Case {
            name: String::new(),
            sheets: indirect_sheets(),
            ops: Vec::new(),
            reads: Vec::new(),
        },
        &[],
    )?;
    apply(&mut workbook, &rename_sheet_operation("S1", "R"))?;
    calculate(&mut workbook);
    Ok(shown(&workbook, "S2", at("A1")?))
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_oracle_leaves_the_text_of_an_indirect_when_a_sheet_is_renamed() -> TestResult {
    let cell = indirect_cell_of_the_oracle_after_a_rename()?;
    assert_eq!(
        formula_of(&cell).map(String::as_str),
        Some("=INDIRECT(\"S1.A1\")")
    );
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_oracle_gives_a_reference_error_for_an_indirect_of_a_renamed_sheet() -> TestResult {
    let cell = indirect_cell_of_the_oracle_after_a_rename()?;
    assert!(
        matches!(&cell, CellValue::Error { text, .. } if text == "#REF!"),
        "{cell:?}"
    );
    Ok(())
}

#[test]
fn the_model_leaves_the_text_of_an_indirect_when_a_sheet_is_renamed() -> TestResult {
    let cell = indirect_cell_of_the_model_after_a_rename()?;
    assert_eq!(
        formula_of(&cell).map(String::as_str),
        Some("=INDIRECT(\"S1.A1\")")
    );
    Ok(())
}

#[test]
fn the_model_gives_a_reference_error_for_an_indirect_of_a_renamed_sheet() -> TestResult {
    let cell = indirect_cell_of_the_model_after_a_rename()?;
    assert!(
        matches!(&cell, CellValue::Error { text, .. } if text == "#REF!"),
        "{cell:?}"
    );
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn undefined_name_reader_recalculates() -> TestResult {
    let sheets = vec![sheet(
        "S1",
        &[
            ("A1", formula("=H")),
            ("B1", formula("=1+1")),
            ("C1", formula("=G")),
        ],
    )];
    let book = stale_book(
        sheets,
        &[("S1", "A1", 5.0), ("S1", "B1", 6.0), ("S1", "C1", 7.0)],
        &[("G", None, "1+1")],
    )?;
    let (found, _) = opened_differences(
        "rename_name_takes_an_undefined_name",
        &book,
        vec![rename_name_op("G", None, "H")],
        &[rename_name_operation("G", None, "H")],
        &[("S1", "A1:C1")],
    )?;
    assert!(found.is_empty(), "{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn clipboard_recalculates_only_what_it_changes() -> TestResult {
    // Every formula has a cached result that it would not give, so a formula that is calculated
    // again shows. A1 and A2 are values; B1 reads A1, C1 reads A1 and A2, E1 reads a cell that a
    // paste writes over, G1 reads nothing that changes.
    let sheets = || {
        vec![
            sheet(
                "S1",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("A2", CellInput::Number(2.0)),
                    ("B1", formula("=A1+1")),
                    ("C1", formula("=A1+A2")),
                    ("E1", formula("=A10+1")),
                    ("G1", formula("=1+1")),
                    ("A10", CellInput::Number(7.0)),
                ],
            ),
            sheet(
                "S2",
                &[("A1", formula("=$S1.A1+1")), ("B1", formula("=2+2"))],
            ),
        ]
    };
    let values = [
        ("S1", "B1", 901.0),
        ("S1", "C1", 902.0),
        ("S1", "E1", 903.0),
        ("S1", "G1", 904.0),
        ("S2", "A1", 905.0),
        ("S2", "B1", 906.0),
    ];
    let reads = [("S1", "A1:G12"), ("S2", "A1:B1")];
    for (label, steps) in [
        (
            "copy_a_value_over_a_value",
            vec![copy_step("S1", "A1")?, paste_step("S1", "A10")?],
        ),
        (
            "copy_a_formula_over_a_value",
            vec![copy_step("S1", "B1")?, paste_step("S1", "A10")?],
        ),
        (
            "cut_a_value",
            vec![cut_step("S1", "A1")?, paste_step("S1", "A10")?],
        ),
        (
            "cut_a_formula",
            vec![cut_step("S1", "B1")?, paste_step("S1", "A10")?],
        ),
        (
            "cut_cells_that_are_read",
            vec![cut_step("S1", "A1:A2")?, paste_step("S1", "A20")?],
        ),
        (
            "copy_into_another_sheet",
            vec![copy_step("S1", "A1")?, paste_step("S2", "C1")?],
        ),
    ] {
        let book = stale_book(sheets(), &values, &[])?;
        let (ops, operations): (Vec<Op>, Vec<Operation>) = steps
            .into_iter()
            .map(|step| (step.oracle, step.model))
            .unzip();
        let (found, _) = opened_differences(
            &format!("clipboard_stale_{label}"),
            &book,
            ops,
            &operations,
            &reads,
        )?;
        assert!(found.is_empty(), "{label}\n{}", found.join("\n"));
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn formulas_that_name_the_place_of_a_cell_calculate_again_when_it_changes_kind() -> TestResult {
    // B1 and B2 read only whether A1 holds a formula, and its row.
    let sheets = || {
        vec![sheet(
            "S1",
            &[
                ("A1", formula("=1+1")),
                ("B1", formula("=IF(ISFORMULA(A1),1,0)")),
                ("B2", formula("=ROW(A1)+0")),
                ("C1", CellInput::Number(5.0)),
                ("D1", formula("=IF(ISFORMULA(C1),1,0)")),
            ],
        )]
    };
    let values = [
        ("S1", "A1", 901.0),
        ("S1", "B1", 902.0),
        ("S1", "B2", 903.0),
        ("S1", "D1", 904.0),
    ];
    for (label, steps) in [
        (
            "a_constant_over_a_formula",
            vec![copy_step("S1", "C1")?, paste_step("S1", "A1")?],
        ),
        (
            "a_formula_over_a_constant",
            vec![copy_step("S1", "A1")?, paste_step("S1", "C1")?],
        ),
    ] {
        let book = stale_book(sheets(), &values, &[])?;
        let (ops, operations): (Vec<Op>, Vec<Operation>) = steps
            .into_iter()
            .map(|step| (step.oracle, step.model))
            .unzip();
        let (found, _) = opened_differences(
            &format!("clipboard_place_{label}"),
            &book,
            ops,
            &operations,
            &[("S1", "A1:D2")],
        )?;
        assert!(found.is_empty(), "{label}\n{}", found.join("\n"));
    }
    Ok(())
}

/// The sheet of the probes of the names that formulas read through `INDIRECT` or that a local name
/// hides.
fn names_read_sheet() -> Vec<SheetSpec> {
    vec![sheet(
        "S1",
        &[
            ("A1", CellInput::Number(1.0)),
            ("A2", CellInput::Number(2.0)),
            ("B1", formula("=G+10")),
            ("B2", formula("=INDIRECT(\"G\")")),
            ("B3", formula("=H+100")),
            ("B4", formula("=INDIRECT(\"H\")")),
        ],
    )]
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn names_read_through_indirect_and_hidden_by_a_local_name() -> TestResult {
    // G is a name of the workbook and H one of the workbook that a local name of the sheet hides.
    let names = [
        ("G", None, "S1!$A$1"),
        ("H", None, "S1!$A$1"),
        ("H", Some(0), "S1!$A$2"),
    ];
    let values = [
        ("S1", "B1", 901.0),
        ("S1", "B2", 902.0),
        ("S1", "B3", 903.0),
        ("S1", "B4", 904.0),
    ];
    let mut all = Vec::new();
    for (label, ops, operations) in [
        (
            "delete_the_name",
            vec![Op::DeleteName {
                name: "G".to_owned(),
                sheet: None,
            }],
            vec![Operation::delete_name(sheetrs_ops::NameRef {
                name: "G".to_owned(),
                sheet: None,
            })],
        ),
        (
            "delete_the_local_name_that_hides",
            vec![Op::DeleteName {
                name: "H".to_owned(),
                sheet: Some("S1".to_owned()),
            }],
            vec![Operation::delete_name(sheetrs_ops::NameRef {
                name: "H".to_owned(),
                sheet: Some("S1".to_owned()),
            })],
        ),
        (
            "rename_the_name",
            vec![rename_name_op("G", None, "K")],
            vec![rename_name_operation("G", None, "K")],
        ),
        (
            "rename_the_local_name_that_hides",
            vec![rename_name_op("H", Some("S1"), "K")],
            vec![rename_name_operation("H", Some("S1"), "K")],
        ),
    ] {
        let book = stale_book(names_read_sheet(), &values, &names)?;
        let (found, _) = opened_differences(
            &format!("names_indirect_{label}"),
            &book,
            ops,
            &operations,
            &[("S1", "A1:B4")],
        )?;
        all.extend(found.iter().map(|line| format!("{label}: {line}")));
    }
    assert!(all.is_empty(), "\n{}", all.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_rename_of_a_name_between_a_cut_and_its_paste() -> TestResult {
    let sheets = || {
        vec![sheet(
            "S1",
            &[
                ("A1", CellInput::Number(1.0)),
                ("A2", CellInput::Number(2.0)),
                ("B2", formula("=SUM(g)")),
                ("D1", formula("=A1*10")),
                ("E1", formula("=SUM(g)")),
            ],
        )]
    };
    let names = [("g", None, "S1!$A$1:$A$2")];
    let values = [
        ("S1", "B2", 901.0),
        ("S1", "D1", 902.0),
        ("S1", "E1", 903.0),
    ];
    let book = stale_book(sheets(), &values, &names)?;
    let cut = cut_step("S1", "A1:B2")?;
    let paste = paste_step("S1", "A10")?;
    let (found, _) = opened_differences(
        "rename_name_between_cut_and_paste",
        &book,
        vec![cut.oracle, rename_name_op("g", None, "h"), paste.oracle],
        &[
            cut.model,
            rename_name_operation("g", None, "h"),
            paste.model,
        ],
        &[("S1", "A1:E12")],
    )?;
    assert!(found.is_empty(), "{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn calculate_and_calculate_all_over_a_workbook_with_stale_results() -> TestResult {
    let sheets = || {
        vec![sheet(
            "S1",
            &[
                ("A1", CellInput::Number(1.0)),
                ("B1", formula("=A1+1")),
                ("C1", formula("=B1*2")),
                ("D1", formula("=1+1")),
                ("E1", formula("=NOW()*0")),
            ],
        )]
    };
    let values = [
        ("S1", "B1", 901.0),
        ("S1", "C1", 902.0),
        ("S1", "D1", 903.0),
        ("S1", "E1", 904.0),
    ];
    let mut all = Vec::new();
    for (label, op, operation) in [
        (
            "calculate",
            Op::Recalculate,
            Operation::Calculate {
                now: sheetrs_calc::Clock::Fixed(45_000.5),
            },
        ),
        (
            "calculate_all",
            Op::RecalculateHard,
            Operation::CalculateAll {
                now: sheetrs_calc::Clock::Fixed(45_000.5),
            },
        ),
    ] {
        let book = stale_book(sheets(), &values, &[])?;
        let (found, _) = opened_differences(
            &format!("calculate_stale_{label}"),
            &book,
            vec![op],
            &[operation],
            &[("S1", "A1:E1")],
        )?;
        all.extend(found.iter().map(|line| format!("{label}: {line}")));
    }
    assert!(all.is_empty(), "\n{}", all.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn deleting_several_sheets_at_once_is_deleting_them_one_by_one() -> TestResult {
    let sheets = || {
        vec![
            sheet(
                "S1",
                &[
                    ("A1", formula("=$S2.A1+$S3.A1+$S4.A1")),
                    ("A2", formula("=$S3.A1*2")),
                    ("A3", formula("=SUM(NAMED)")),
                    ("A4", formula("=$S4.A1+1")),
                ],
            ),
            sheet("S2", &[("A1", CellInput::Number(2.0))]),
            sheet("S3", &[("A1", CellInput::Number(3.0))]),
            sheet(
                "S4",
                &[("A1", CellInput::Number(4.0)), ("B1", formula("=$S3.A1"))],
            ),
        ]
    };
    let mut all = Vec::new();
    for (label, deleted) in [
        ("two_in_the_middle", vec!["S2", "S3"]),
        ("the_first_two_after_the_one_that_reads", vec!["S3", "S4"]),
        ("in_another_order", vec!["S3", "S2"]),
    ] {
        let case = Case {
            name: format!("delete_sheets_{label}"),
            sheets: sheets(),
            ops: std::iter::once(add_name("NAMED", "$S2.$A$1:$S2.$A$1", None))
                .chain(deleted.iter().map(|name| Op::DeleteSheet {
                    sheet: (*name).to_owned(),
                }))
                .chain([Op::RecalculateHard])
                .collect(),
            reads: vec![read("S1", "A1:A4")],
        };
        let at_once = Operation::Delete {
            target: sheetrs_ops::Refs::of(
                deleted
                    .iter()
                    .map(|name| {
                        sheetrs_ops::SheetRef {
                            sheet: (*name).to_owned(),
                        }
                        .into()
                    })
                    .collect(),
            ),
        };
        let (found, names, workbook) = compare(
            case,
            |workbook| define(workbook, "NAMED", None, "S2!$A$1"),
            &[at_once],
            calculate,
            &[],
            false,
        )?;
        let mut ours = names_of_model(&workbook);
        ours.sort();
        let theirs = deletion_names_of_the_oracle(&names);
        all.extend(found.iter().map(|line| format!("{label}: {line}")));
        if ours != theirs {
            all.push(format!("{label}: names: oracle {theirs:?}, ours {ours:?}"));
        }
    }
    assert!(all.is_empty(), "\n{}", all.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_cut_rewrites_the_names_that_read_its_cells() -> TestResult {
    let sheets = || {
        vec![
            sheet(
                "S1",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("B1", CellInput::Number(2.0)),
                    ("A2", CellInput::Number(3.0)),
                    ("B2", CellInput::Number(4.0)),
                    ("D1", formula("=SUM(inside)")),
                    ("E1", formula("=SUM(partial)")),
                    ("F1", formula("=single")),
                ],
            ),
            sheet("S2", &[("A1", CellInput::Number(9.0))]),
        ]
    };
    let names = [
        ("before", None, "S1!$D$4"),
        ("inside", None, "S1!$A$1:$B$2"),
        ("partial", None, "S1!$A$1:$C$1"),
        ("single", None, "S1!$B$2"),
        ("other_sheet", None, "S2!$A$1"),
        ("local", Some(0), "S1!$A$1"),
        ("after", None, "S1!$D$5"),
    ];
    for (label, steps) in [
        (
            "cut_and_paste",
            vec![cut_step("S1", "A1:B2")?, paste_step("S1", "A10")?],
        ),
        (
            "cut_and_paste_in_another_sheet",
            vec![cut_step("S1", "A1:B2")?, paste_step("S2", "C3")?],
        ),
        (
            "copy_and_paste",
            vec![copy_step("S1", "A1:B2")?, paste_step("S1", "A10")?],
        ),
    ] {
        let book = stale_book(sheets(), &[], &names)?;
        let (ops, operations): (Vec<Op>, Vec<Operation>) = steps
            .into_iter()
            .map(|step| (step.oracle, step.model))
            .unzip();
        let (found, _) = opened_differences(
            &format!("clipboard_names_{label}"),
            &book,
            ops,
            &operations,
            &[("S1", "A1:F12"), ("S2", "A1:D4")],
        )?;
        assert!(found.is_empty(), "{label}\n{}", found.join("\n"));
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_paste_of_a_formula_that_reads_a_name_that_is_not_defined() -> TestResult {
    let sheets = || {
        vec![
            sheet(
                "S1",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("B1", formula("=SUM(nodef)")),
                    ("C1", formula("=nodef+1")),
                ],
            ),
            sheet("S2", &[]),
        ]
    };
    for (label, steps) in [
        (
            "copy",
            vec![copy_step("S1", "B1:C1")?, paste_step("S1", "A10")?],
        ),
        (
            "cut",
            vec![cut_step("S1", "B1:C1")?, paste_step("S1", "A10")?],
        ),
        (
            "copy_to_another_sheet",
            vec![copy_step("S1", "B1:C1")?, paste_step("S2", "A10")?],
        ),
    ] {
        let book = stale_book(sheets(), &[], &[])?;
        let (ops, operations): (Vec<Op>, Vec<Operation>) = steps
            .into_iter()
            .map(|step| (step.oracle, step.model))
            .unzip();
        let (found, _) = opened_differences(
            &format!("clipboard_undefined_name_{label}"),
            &book,
            ops,
            &operations,
            &[("S1", "A1:F12"), ("S2", "A1:D12")],
        )?;
        assert!(found.is_empty(), "{label}\n{}", found.join("\n"));
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_name_deleted_between_a_cut_and_its_paste() -> TestResult {
    let sheets = || {
        vec![
            sheet(
                "S1",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("B1", CellInput::Number(2.0)),
                    ("A2", CellInput::Number(3.0)),
                    ("B2", formula("=SUM(gone)+scoped")),
                    ("D1", formula("=SUM(gone)")),
                    ("E1", formula("=scoped")),
                ],
            ),
            sheet("S2", &[]),
        ]
    };
    let names = [
        ("gone", None, "S1!$A$1:$A$2"),
        ("scoped", Some(0), "S1!$B$1"),
        ("scoped", None, "S1!$B$2"),
    ];
    for (label, name, scope) in [
        ("global", "gone", None),
        ("scoped_to_the_sheet", "scoped", Some("S1")),
    ] {
        let book = stale_book(sheets(), &[], &names)?;
        let cut = cut_step("S1", "A1:B2")?;
        let paste = paste_step("S1", "A10")?;
        let (found, _) = opened_differences(
            &format!("clipboard_name_deleted_{label}"),
            &book,
            vec![
                cut.oracle,
                Op::DeleteName {
                    name: name.to_owned(),
                    sheet: scope.map(str::to_owned),
                },
                paste.oracle,
            ],
            &[
                cut.model,
                Operation::delete_name(sheetrs_ops::NameRef {
                    name: name.to_owned(),
                    sheet: scope.map(str::to_owned),
                }),
                paste.model,
            ],
            &[("S1", "A1:F12")],
        )?;
        assert!(found.is_empty(), "{label}\n{}", found.join("\n"));
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_sheet_deleted_between_a_clip_and_its_paste() -> TestResult {
    let sheets = || {
        vec![
            sheet(
                "S1",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("B1", formula("=A1+$S2.A1")),
                    ("D1", formula("=$S3.A1*2")),
                ],
            ),
            sheet("S2", &[("A1", CellInput::Number(5.0))]),
            sheet("S3", &[("A1", CellInput::Number(7.0))]),
            sheet("S4", &[("A1", CellInput::Number(11.0))]),
        ]
    };
    let mut all = Vec::new();
    for (label, cutting, deleted, to) in [
        ("copy_delete_the_read_sheet", false, "S2", ("S1", "A10")),
        ("cut_delete_the_read_sheet", true, "S2", ("S1", "A10")),
        ("copy_delete_the_last_sheet", false, "S4", ("S1", "A10")),
        ("copy_delete_the_target_sheet", false, "S4", ("S2", "A10")),
        ("cut_delete_the_last_sheet", true, "S4", ("S2", "A10")),
        (
            "copy_delete_the_sheet_read_by_a_part",
            false,
            "S3",
            ("S1", "A10"),
        ),
    ] {
        let step = if cutting {
            cut_step("S1", "A1:D1")?
        } else {
            copy_step("S1", "A1:D1")?
        };
        let paste = paste_step(to.0, to.1)?;
        let case = Case {
            name: format!("sheet_between_{label}"),
            sheets: sheets(),
            ops: vec![
                step.oracle,
                Op::DeleteSheet {
                    sheet: deleted.to_owned(),
                },
                paste.oracle,
            ],
            reads: std::iter::once("S1")
                .chain(
                    ["S2", "S3", "S4"]
                        .into_iter()
                        .filter(|name| *name != deleted),
                )
                .map(|name| read(name, "A1:H12"))
                .collect(),
        };
        let found = differences(
            case,
            &[step.model, Operation::delete_sheet(deleted), paste.model],
            &[],
        )?;
        all.extend(found.iter().map(|line| format!("{label}: {line}")));
    }
    assert!(all.is_empty(), "\n{}", all.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn searching_values_recalculates_the_readers_cell_by_cell() -> TestResult {
    let sheets = || {
        vec![sheet(
            "S1",
            &[
                ("A1", CellInput::Text("foo".to_owned())),
                ("A2", CellInput::Text("foo".to_owned())),
                ("B1", formula("=A1")),
                ("B2", formula("=A2&\"foo\"")),
                ("C1", formula("=B1")),
                ("D1", CellInput::Text("foo".to_owned())),
                ("D2", formula("=D1")),
            ],
        )]
    };
    let mut all = Vec::new();
    for (label, range, search) in [
        ("whole_sheet", "A1:D3", "foo"),
        ("a_chain", "A1:C1", "foo"),
        ("the_reader_first", "B1:B2", "foo"),
        ("a_column_of_readers", "A1:A2", "foo"),
        ("a_search_that_a_reader_stops_matching", "A1:D2", "fo"),
    ] {
        let case = Case {
            name: format!("find_replace_incremental_{label}"),
            sheets: sheets(),
            ops: vec![
                Op::FindReplace {
                    sheet: "S1".to_owned(),
                    range: range.to_owned(),
                    search: search.to_owned(),
                    replace: "zap".to_owned(),
                    case_sensitive: false,
                    whole_cell: false,
                    values: true,
                    options: sheetrs_testkit::case::SearchOptions::default(),
                },
                Op::Recalculate,
            ],
            reads: vec![read("S1", "A1:D3")],
        };
        let (first, last) = range.split_once(':').ok_or("a range")?;
        let operation = Operation::FindReplace {
            within: cells_ref("S1", first, last)?.into(),
            search: sheetrs_ops::Search {
                text: search.to_owned(),
                matching: sheetrs_ops::Matching::Contains,
                case_sensitive: false,
                by_row: false,
                syntax: sheetrs_ops::Syntax::Text,
                look_in: sheetrs_ops::SearchIn::Values,
                filtered_rows: false,
            },
            replacement: "zap".to_owned(),
        };
        let found = differences_with(case, calculated_all, &[operation], recalculated, &[])?;
        all.extend(found.iter().map(|line| format!("{label}: {line}")));
    }
    assert!(all.is_empty(), "\n{}", all.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_replacement_is_typed_as_the_office_types_it() -> TestResult {
    let typed = [
        "=1+1",
        "1 1/2",
        "-2 3/4",
        "0 3/4",
        "1 1/0",
        "=SUM(1;2)",
        "=SUM($S1.B1;B2)+1",
        "=B1&\"a.b;c\"",
        "'=1",
        " =1",
        "TRUE",
        "true",
        "False",
        "1/2/2020",
        "2020-01-02",
        "50%",
        "'abc",
        "12:30",
        "1e3",
        " 7 ",
        "1,5",
        "$5",
        "+3",
        "-3",
        "0x10",
        "1.",
        ".5",
        "007",
        "#N/A",
        "1 000",
        "(5)",
        "-5%",
        "5-",
        "1/2",
    ];
    let mut all = Vec::new();
    for text in typed {
        let case = Case {
            name: "typed".to_owned(),
            sheets: vec![sheet("S1", &[("A1", CellInput::Text("x".to_owned()))])],
            ops: vec![Op::FindReplace {
                sheet: "S1".to_owned(),
                range: "A1".to_owned(),
                search: "x".to_owned(),
                replace: text.to_owned(),
                case_sensitive: false,
                whole_cell: true,
                values: true,
                options: sheetrs_testkit::case::SearchOptions::default(),
            }],
            reads: vec![read("S1", "A1")],
        };
        let operation = Operation::FindReplace {
            within: cells_ref("S1", "A1", "A1")?.into(),
            search: sheetrs_ops::Search {
                text: "x".to_owned(),
                matching: sheetrs_ops::Matching::Whole,
                case_sensitive: false,
                by_row: false,
                syntax: sheetrs_ops::Syntax::Text,
                look_in: sheetrs_ops::SearchIn::Values,
                filtered_rows: false,
            },
            replacement: text.to_owned(),
        };
        let found = differences_with(case, calculated_all, &[operation], recalculated, &[])?;
        all.extend(found.iter().map(|line| format!("{text:?}: {line}")));
    }
    assert!(all.is_empty(), "\n{}", all.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_replacement_sees_a_reader_through_indirect_and_offset() -> TestResult {
    let mut all = Vec::new();
    for (name, reader) in [
        ("indirect", "=INDIRECT(\"A1\")"),
        ("offset", "=OFFSET(B1;0;-1)"),
        ("offset_of_a_range", "=SUM(OFFSET(B1;0;-1))&\"x\""),
    ] {
        let case = Case {
            name: name.to_owned(),
            sheets: vec![sheet(
                "S1",
                &[
                    ("A1", CellInput::Text("x".to_owned())),
                    ("B1", formula(reader)),
                ],
            )],
            ops: vec![Op::FindReplace {
                sheet: "S1".to_owned(),
                range: "A1:B1".to_owned(),
                search: "x".to_owned(),
                replace: "y".to_owned(),
                case_sensitive: false,
                whole_cell: false,
                values: true,
                options: sheetrs_testkit::case::SearchOptions::default(),
            }],
            reads: vec![read("S1", "A1:B1")],
        };
        let operation = Operation::FindReplace {
            within: cells_ref("S1", "A1", "B1")?.into(),
            search: sheetrs_ops::Search {
                text: "x".to_owned(),
                matching: sheetrs_ops::Matching::Contains,
                case_sensitive: false,
                by_row: false,
                syntax: sheetrs_ops::Syntax::Text,
                look_in: sheetrs_ops::SearchIn::Values,
                filtered_rows: false,
            },
            replacement: "y".to_owned(),
        };
        let found = differences_with(case, calculated_all, &[operation], recalculated, &[])?;
        all.extend(found.iter().map(|line| format!("{name}: {line}")));
    }
    assert!(all.is_empty(), "\n{}", all.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_search_for_an_empty_text_changes_nothing() -> TestResult {
    for values in [false, true] {
        let case = Case {
            name: "find_replace_empty".to_owned(),
            sheets: vec![sheet(
                "S1",
                &[
                    ("A1", CellInput::Text("foo".to_owned())),
                    ("A2", CellInput::Number(12.0)),
                    ("B1", formula("=LEN(A1)")),
                    ("B2", formula("=\"x\"&A2")),
                ],
            )],
            ops: vec![
                Op::FindReplace {
                    sheet: "S1".to_owned(),
                    range: "A1:B4".to_owned(),
                    search: String::new(),
                    replace: "zap".to_owned(),
                    case_sensitive: false,
                    whole_cell: false,
                    values,
                    options: sheetrs_testkit::case::SearchOptions::default(),
                },
                Op::Recalculate,
            ],
            reads: vec![read("S1", "A1:B4")],
        };
        let mode = if values {
            sheetrs_ops::SearchIn::Values
        } else {
            sheetrs_ops::SearchIn::Formulas
        };
        let found = differences(case, &[replace_in_model("", "zap", mode)], &[])?;
        assert!(found.is_empty(), "values {values}\n{}", found.join("\n"));
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn find_replace_recalculates_only_what_reads_what_it_changes() -> TestResult {
    // Every formula has a cached result that it would not give, so a formula that is calculated
    // again shows.
    let sheets = vec![sheet(
        "S1",
        &[
            ("A1", CellInput::Text("foo".to_owned())),
            ("A2", CellInput::Number(12.0)),
            ("B1", formula("=LEN(A1)")),
            ("B2", formula("=A2*10")),
            ("C1", formula("=1+1")),
            ("D1", formula("=LEN(\"foo\")")),
            ("E1", formula("=D1+1")),
        ],
    )];
    let book = stale_book(
        sheets,
        &[
            ("S1", "B1", 901.0),
            ("S1", "B2", 902.0),
            ("S1", "C1", 903.0),
            ("S1", "D1", 904.0),
            ("S1", "E1", 905.0),
        ],
        &[],
    )?;
    let (found, _) = opened_differences(
        "find_replace_stale",
        &book,
        vec![Op::FindReplace {
            sheet: "S1".to_owned(),
            range: "A1:E2".to_owned(),
            search: "foo".to_owned(),
            replace: "zap".to_owned(),
            case_sensitive: false,
            whole_cell: false,
            values: false,
            options: sheetrs_testkit::case::SearchOptions::default(),
        }],
        &[Operation::FindReplace {
            within: cells_ref("S1", "A1", "E2")?.into(),
            search: sheetrs_ops::Search {
                text: "foo".to_owned(),
                matching: sheetrs_ops::Matching::Contains,
                case_sensitive: false,
                by_row: false,
                syntax: sheetrs_ops::Syntax::Text,
                look_in: sheetrs_ops::SearchIn::Formulas,
                filtered_rows: false,
            },
            replacement: "zap".to_owned(),
        }],
        &[("S1", "A1:E2")],
    )?;
    assert!(found.is_empty(), "{}", found.join("\n"));
    Ok(())
}

/// The sheets `S1` and `S2` with a text in each cell of `A1:C3`.
fn lettered_sheets() -> Vec<SheetSpec> {
    ["S1", "S2"]
        .iter()
        .enumerate()
        .map(|(number, name)| {
            let cells: Vec<(String, CellInput)> = ["A", "B", "C"]
                .iter()
                .flat_map(|column| (1..=3).map(move |row| format!("{column}{row}")))
                .enumerate()
                .map(|(index, address)| {
                    (address, CellInput::Text(format!("S{}{index}", number + 1)))
                })
                .collect();
            let borrowed: Vec<(&str, CellInput)> = cells
                .iter()
                .map(|(address, content)| (address.as_str(), content.clone()))
                .collect();
            sheet(name, &borrowed)
        })
        .collect()
}

/// A name that is defined in the oracle, in its grammar, and in the model, in the grammar of XLSX.
struct DefinedName {
    name: &'static str,
    scope: Option<&'static str>,
    oracle: &'static str,
    model: &'static str,
}

impl DefinedName {
    fn in_oracle(&self) -> Op {
        Op::AddName {
            name: self.name.to_owned(),
            expression: self.oracle.to_owned(),
            sheet: self.scope.map(str::to_owned),
        }
    }

    fn in_model(&self, workbook: &mut Workbook) {
        let scope = self
            .scope
            .and_then(|scope| workbook.sheets().position(|view| view.name() == scope));
        workbook.define_name(sheetrs_core::NamedExpression {
            name: self.name.to_owned(),
            scope,
            expression: self.model.to_owned(),
            base: sheetrs_core::CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
    }
}

fn global_name(name: &'static str, oracle: &'static str, model: &'static str) -> DefinedName {
    DefinedName {
        name,
        scope: None,
        oracle,
        model,
    }
}

fn local_name(
    name: &'static str,
    scope: &'static str,
    oracle: &'static str,
    model: &'static str,
) -> DefinedName {
    DefinedName {
        name,
        scope: Some(scope),
        oracle,
        model,
    }
}

fn name_case(defined: &[DefinedName], op: Op) -> Case {
    Case {
        name: "a_name_as_a_reference".to_owned(),
        sheets: lettered_sheets(),
        ops: defined
            .iter()
            .map(DefinedName::in_oracle)
            .chain([op])
            .collect(),
        reads: vec![read("S1", "A1:C3"), read("S2", "A1:C3")],
    }
}

fn name_reference(name: &str, scope: Option<&str>) -> sheetrs_ops::NameRef {
    sheetrs_ops::NameRef {
        name: name.to_owned(),
        sheet: scope.map(str::to_owned),
    }
}

fn clear_named(target: &sheetrs_ops::NameRef) -> Op {
    Op::ClearNamed {
        name: target.name.clone(),
        sheet: target.sheet.clone(),
    }
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn clearing_name_empties_range() -> TestResult {
    let both = || {
        vec![
            global_name("N", "$S1.$A$1", "S1!$A$1"),
            local_name("N", "S1", "$S1.$B$1", "S1!$B$1"),
        ]
    };
    let cases = [
        (
            "a range of the sheet",
            vec![global_name("N", "$S1.$A$1:$A$2", "S1!$A$1:$A$2")],
            name_reference("N", None),
        ),
        (
            "the name does not mind case",
            vec![global_name("N", "$S1.$A$1", "S1!$A$1")],
            name_reference("n", None),
        ),
        (
            "a range of another sheet",
            vec![global_name("N", "$S2.$A$1:$A$2", "S2!$A$1:$A$2")],
            name_reference("N", None),
        ),
        (
            "corners in the other order",
            vec![global_name("N", "$S1.$B$2:$A$1", "S1!$B$2:$A$1")],
            name_reference("N", None),
        ),
        (
            "whole column",
            vec![global_name(
                "N",
                "$S1.$B$1:$B$1048576",
                "S1!$B$1:$B$1048576",
            )],
            name_reference("N", None),
        ),
        (
            "a run of sheets stands for the first",
            vec![global_name("N", "$S1.$A$1:$S2.$A$2", "S1:S2!$A$1:$A$2")],
            name_reference("N", None),
        ),
        (
            "a reference without sheet is in the first sheet",
            vec![local_name("N", "S2", "B2", "B2")],
            name_reference("N", Some("S2")),
        ),
        (
            "a name of a sheet",
            vec![local_name("N", "S1", "$S1.$B$1", "S1!$B$1")],
            name_reference("N", Some("S1")),
        ),
        (
            "the name of the workbook when both exist",
            both(),
            name_reference("N", None),
        ),
        (
            "the name of the sheet when both exist",
            both(),
            name_reference("N", Some("S1")),
        ),
    ];
    for (label, defined, target) in cases {
        let found = differences_with(
            name_case(&defined, clear_named(&target)),
            |workbook| {
                for name in &defined {
                    name.in_model(workbook);
                }
            },
            &[Operation::Clear {
                target: target.into(),
                notes: Notes::Keep,
            }],
            |_| {},
            &[],
        )?;
        assert!(found.is_empty(), "{label}\n{}", found.join("\n"));
    }
    Ok(())
}

/// The definitions that cannot be taken as a range, the name that is asked as one, and whether the
/// name is not defined as the one that is asked.
fn names_refused_as_a_range() -> Vec<(&'static str, Vec<DefinedName>, sheetrs_ops::NameRef, bool)> {
    vec![
        (
            "several areas",
            vec![global_name(
                "N",
                "$S1.$A$1:$A$2~$S1.$C$1",
                "(S1!$A$1:$A$2,S1!$C$1)",
            )],
            name_reference("N", None),
            false,
        ),
        (
            "a formula",
            vec![global_name("N", "SUM($S1.$A$1:$A$2)", "SUM(S1!$A$1:$A$2)")],
            name_reference("N", None),
            false,
        ),
        (
            "a constant",
            vec![global_name("N", "5", "5")],
            name_reference("N", None),
            false,
        ),
        (
            "a reference that was deleted",
            vec![global_name("N", "#REF!", "#REF!")],
            name_reference("N", None),
            false,
        ),
        (
            "a sheet that is not there",
            vec![global_name("N", "$Zzz.$A$1", "Zzz!$A$1")],
            name_reference("N", None),
            false,
        ),
        (
            "another name",
            vec![
                global_name("M", "$S1.$A$1", "S1!$A$1"),
                global_name("N", "M", "M"),
            ],
            name_reference("N", None),
            false,
        ),
        (
            "a name of the workbook asked as one of a sheet",
            vec![global_name("N", "$S1.$A$1", "S1!$A$1")],
            name_reference("N", Some("S1")),
            true,
        ),
        (
            "a name of a sheet asked as one of the workbook",
            vec![local_name("N", "S1", "$S1.$B$1", "S1!$B$1")],
            name_reference("N", None),
            true,
        ),
    ]
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_oracle_refuses_to_clear_a_name_that_is_not_a_range() {
    for (label, defined, target, _) in names_refused_as_a_range() {
        let case = name_case(&defined, clear_named(&target));
        assert!(
            oracle::run(&[case])
                .and_then(oracle::Report::into_observed)
                .is_err(),
            "{label}: the oracle clears"
        );
    }
}

#[test]
fn the_model_refuses_to_clear_a_name_that_is_not_a_range() -> TestResult {
    for (label, defined, target, undefined) in names_refused_as_a_range() {
        let mut workbook = workbook_of(&name_case(&defined, Op::Recalculate), &[])?;
        for name in &defined {
            name.in_model(&mut workbook);
        }
        let result = apply(
            &mut workbook,
            &Operation::Clear {
                target: target.into(),
                notes: Notes::Keep,
            },
        );
        if undefined {
            assert!(matches!(result, Err(Error::NoSuchName(_))), "{label}");
        } else {
            assert!(matches!(result, Err(Error::NotARange(_))), "{label}");
        }
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn replacing_name_changes_range() -> TestResult {
    let defined = [global_name("N", "$S1.$A$1:$A$2", "S1!$A$1:$A$2")];
    let case = name_case(
        &defined,
        Op::FindReplace {
            sheet: "S1".to_owned(),
            range: "N".to_owned(),
            search: "S".to_owned(),
            replace: "Z".to_owned(),
            case_sensitive: true,
            whole_cell: false,
            values: false,
            options: sheetrs_testkit::case::SearchOptions::default(),
        },
    );
    let found = differences_with(
        case,
        |workbook| defined[0].in_model(workbook),
        &[Operation::FindReplace {
            within: name_reference("N", None).into(),
            search: sheetrs_ops::Search {
                text: "S".to_owned(),
                matching: sheetrs_ops::Matching::Contains,
                case_sensitive: true,
                by_row: false,
                syntax: sheetrs_ops::Syntax::Text,
                look_in: sheetrs_ops::SearchIn::Formulas,
                filtered_rows: false,
            },
            replacement: "Z".to_owned(),
        }],
        |_| {},
        &[],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// Three sheets that read each other with single references, runs of sheets, `INDIRECT` and names.
fn deletion_sheets() -> Vec<SheetSpec> {
    vec![
        sheet(
            "S1",
            &[
                ("B1", CellInput::Number(1.0)),
                ("A1", formula("=$S2.B1")),
                ("A2", formula("=SUM($S2.B1:B3)")),
                ("A3", formula("=SUM($S1.B1:$S3.B1)")),
                ("A4", formula("=SUM($S2.B1:$S3.B1)")),
                ("A5", formula("=SUM($S1.B1:$S2.B1)")),
                ("A8", formula("=$S3.B1")),
                ("A9", formula("=NmTwo")),
                ("A10", formula("=NmThree")),
                ("A11", formula("=NmTT")),
                ("A12", formula("=SUM(NmTwo;1)")),
                ("A13", formula("=SUM($S2.B1:B3;$S3.B1)")),
                ("A14", formula("=$S2.B1+$S3.B1")),
                ("A15", formula("=$S2.B2*2")),
            ],
        ),
        sheet(
            "S2",
            &[
                ("B1", CellInput::Number(5.0)),
                ("B2", CellInput::Number(6.0)),
                ("B3", CellInput::Number(7.0)),
                ("A1", formula("=LocTwo")),
                ("A2", formula("=$S3.B1")),
            ],
        ),
        sheet(
            "S3",
            &[
                ("B1", CellInput::Number(10.0)),
                ("A1", formula("=LocThree")),
                ("A2", formula("=$S2.B1")),
                ("A3", formula("=SUM($S1.B1:$S3.B1)")),
                ("A4", formula("=LocThreeB")),
            ],
        ),
    ]
}

fn deletion_names() -> Vec<Op> {
    vec![
        add_name("NmTwo", "$S2.$B$1", None),
        add_name("NmThree", "$S3.$B$1", None),
        add_name("NmTT", "$S2.$B$1:$S3.$B$1", None),
        add_name("LocTwo", "$S2.$B$2", Some("S2")),
        add_name("LocThree", "$S2.$B$3", Some("S3")),
        add_name("LocThreeB", "$S3.$B$1", Some("S3")),
    ]
}

/// A name written as the oracle writes it, in the shape that the model's names have: a range of
/// sheets as `S2:S3!$B$1`, a lost reference as `#ref!` alone, and a range that ends where it
/// starts as that cell.
fn name_as_the_model_writes_it(content: &str) -> String {
    if content.contains("#REF!") {
        return "#ref!".to_owned();
    }
    let text = plain(&to_xlsx(&content.replace('\'', "")));
    let collapsed = collapse_equal_ends(&text);
    match collapsed.split_once(':') {
        Some((first, last)) => match (first.split_once('!'), last.split_once('!')) {
            (Some((from, cells)), Some((to, other))) if cells == other => {
                format!("{from}:{to}!{cells}")
            }
            _ => collapsed,
        },
        None => collapsed,
    }
}

fn deletion_names_of_the_oracle(names: &[NamedRangeState]) -> Vec<(String, String, String)> {
    let mut found: Vec<_> = names
        .iter()
        .map(|name| {
            (
                name.scope.clone().unwrap_or_default(),
                name.name.clone(),
                name_as_the_model_writes_it(&name.content),
            )
        })
        .collect();
    found.sort();
    found
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn deleting_sheet_reads_ref_drops_names() -> TestResult {
    for deleted in ["S2", "S1", "S3", "s2"] {
        let mut ops = deletion_names();
        ops.push(Op::RecalculateHard);
        ops.push(Op::DeleteSheet {
            sheet: deleted.to_owned(),
        });
        ops.push(Op::Recalculate);
        let remaining: Vec<&str> = ["S1", "S2", "S3"]
            .into_iter()
            .filter(|name| !name.eq_ignore_ascii_case(deleted))
            .collect();
        let reads = [("S1", "A1:A15"), ("S2", "A1:A2"), ("S3", "A1:A4")]
            .into_iter()
            .filter(|(sheet, _)| remaining.contains(sheet))
            .map(|(sheet, range)| read(sheet, range))
            .collect();
        let case = Case {
            name: "delete_sheet".to_owned(),
            sheets: deletion_sheets(),
            ops,
            reads,
        };
        let (found, names, workbook) = compare(
            case,
            |workbook| {
                define(workbook, "NmTwo", None, "S2!$B$1");
                define(workbook, "NmThree", None, "S3!$B$1");
                define(workbook, "NmTT", None, "S2:S3!$B$1");
                define(workbook, "LocTwo", Some(1), "S2!$B$2");
                define(workbook, "LocThree", Some(2), "S2!$B$3");
                define(workbook, "LocThreeB", Some(2), "S3!$B$1");
                for (sheet, pos, text) in [
                    (0, CellPos { row: 2, col: 0 }, "SUM(S1:S3!B1)"),
                    (0, CellPos { row: 3, col: 0 }, "SUM(S2:S3!B1)"),
                    (0, CellPos { row: 4, col: 0 }, "SUM(S1:S2!B1)"),
                    (2, CellPos { row: 2, col: 0 }, "SUM(S1:S3!B1)"),
                ] {
                    workbook
                        .set_formula_text(sheet, pos, text, false)
                        .expect("the sheet is there");
                }
            },
            &[Operation::delete_sheet(deleted)],
            calculate,
            &[],
            true,
        )?;
        let mut found = found;
        let ours: Vec<(String, String, String)> = {
            let mut names = names_of_model(&workbook);
            names.sort();
            names
        };
        let theirs = deletion_names_of_the_oracle(&names);
        if ours != theirs {
            found.push(format!("names: oracle {theirs:?}, ours {ours:?}"));
        }
        assert!(found.is_empty(), "delete {deleted}\n{}", found.join("\n"));
        assert_eq!(
            sheet_names_of(&workbook),
            remaining,
            "delete {deleted}: the sheets that are left"
        );
    }
    Ok(())
}

/// The error of the oracle when it deletes `delete` from a workbook of `sheets`, if it has one.
fn deletion_error_of_the_oracle(
    sheets: &[&str],
    delete: &str,
) -> Result<Option<String>, Box<dyn std::error::Error>> {
    let case = Case {
        name: "delete_sheet".to_owned(),
        sheets: sheets.iter().map(|name| sheet(name, &[])).collect(),
        ops: vec![Op::DeleteSheet {
            sheet: delete.to_owned(),
        }],
        reads: vec![],
    };
    Ok(match oracle::run(&[case])?.results.into_iter().next() {
        Some(oracle::Outcome::Failed { error, .. }) => Some(error),
        _ => None,
    })
}

fn model_of_empty_sheets(sheets: &[&str]) -> Result<Workbook, Box<dyn std::error::Error>> {
    workbook_of(
        &Case {
            name: String::new(),
            sheets: sheets.iter().map(|name| sheet(name, &[])).collect(),
            ops: Vec::new(),
            reads: Vec::new(),
        },
        &[],
    )
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_only_sheet_is_not_deleted() -> TestResult {
    assert!(
        deletion_error_of_the_oracle(&["S1"], "S1")?
            .is_some_and(|error| error.contains("RuntimeException"))
    );
    let mut alone = model_of_empty_sheets(&["S1"])?;
    assert!(matches!(
        apply(&mut alone, &Operation::delete_sheet("S1")),
        Err(Error::LastSheet)
    ));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn deleting_a_sheet_that_is_not_there_is_an_error() -> TestResult {
    assert!(
        deletion_error_of_the_oracle(&["S1", "S2"], "Missing")?
            .is_some_and(|error| error.contains("NoSuchElementException"))
    );
    let mut two = model_of_empty_sheets(&["S1", "S2"])?;
    assert!(matches!(
        apply(&mut two, &Operation::delete_sheet("Missing")),
        Err(Error::NoSuchSheet(_))
    ));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_name_of_a_sheet_to_delete_is_found_without_regard_to_case() -> TestResult {
    assert!(deletion_error_of_the_oracle(&["S1", "S2"], "s2")?.is_none());
    let mut two = model_of_empty_sheets(&["S1", "S2"])?;
    apply(&mut two, &Operation::delete_sheet("s2"))?;
    assert_eq!(sheet_names_of(&two), ["S1"]);
    Ok(())
}

/// What the oracle reads in S1 after the sheet `deleted` is deleted, and the workbook of the model
/// after the same deletion.
fn indirect_after_deleting(
    deleted: &str,
) -> Result<(Observed, Workbook), Box<dyn std::error::Error>> {
    let case = Case {
        name: "delete_sheet_indirect".to_owned(),
        sheets: vec![
            sheet(
                "S1",
                &[
                    ("A1", formula("=INDIRECT(\"$S2.B1\")")),
                    ("A2", formula("=INDIRECT(\"$S3.B1\")")),
                ],
            ),
            sheet("S2", &[("B1", CellInput::Number(5.0))]),
            sheet("S3", &[("B1", CellInput::Number(10.0))]),
        ],
        ops: vec![
            Op::RecalculateHard,
            Op::DeleteSheet {
                sheet: deleted.to_owned(),
            },
            Op::Recalculate,
        ],
        reads: vec![read("S1", "A1:A2")],
    };
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    let mut workbook = Workbook::new();
    for (name, cells) in [
        (
            "S1",
            vec![
                (0, Some(r#"INDIRECT("S2!B1")"#)),
                (1, Some(r#"INDIRECT("S3!B1")"#)),
            ],
        ),
        ("S2", vec![(1, None)]),
        ("S3", vec![(1, None)]),
    ] {
        let mut builder = workbook.sheet_builder(name);
        for (row, text) in cells {
            let (pos, value) = match name {
                "S1" => (CellPos { row, col: 0 }, 0.0),
                "S2" => (CellPos { row: 0, col: 1 }, 5.0),
                _ => (CellPos { row: 0, col: 1 }, 10.0),
            };
            builder.set(
                pos,
                &Cell {
                    value: Value::Number(value),
                    formula: text.map(|text| Formula::Text(text.to_owned())),
                    stale: false,
                },
            )?;
        }
        builder.finish();
    }
    apply(&mut workbook, &Operation::delete_sheet(deleted))?;
    calculate(&mut workbook);
    Ok((observed, workbook))
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn an_indirect_to_a_deleted_sheet_keeps_its_text() -> TestResult {
    for deleted in ["S2", "S3"] {
        let (observed, workbook) = indirect_after_deleting(deleted)?;
        for row in 0..observed.reads[0].cells.len() {
            let ours = shown(
                &workbook,
                "S1",
                CellPos {
                    row: u32::try_from(row)?,
                    col: 0,
                },
            );
            let text = formula_of(&ours).cloned().unwrap_or_default();
            assert!(
                text.to_lowercase().contains("indirect"),
                "the text stays: {text}"
            );
        }
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn an_indirect_to_a_deleted_sheet_gives_what_the_oracle_gives() -> TestResult {
    for deleted in ["S2", "S3"] {
        let (observed, workbook) = indirect_after_deleting(deleted)?;
        for (row, oracle_cell) in observed.reads[0].cells.iter().enumerate() {
            let ours = shown(
                &workbook,
                "S1",
                CellPos {
                    row: u32::try_from(row)?,
                    col: 0,
                },
            );
            let both_error = matches!(
                (&oracle_cell[0], &ours),
                (CellValue::Error { text: a, .. }, CellValue::Error { text: b, .. }) if a == b
            );
            let both_number = matches!(
                (&oracle_cell[0], &ours),
                (CellValue::Number { v: a, .. }, CellValue::Number { v: b, .. }) if a.to_bits() == b.to_bits()
            );
            assert!(
                both_error || both_number,
                "delete {deleted}, row {row}: oracle {oracle_cell:?}, ours {ours:?}"
            );
        }
    }
    Ok(())
}

/// Every kind of call that leaves out hidden rows, or not, over `S1!A2:A11` (the powers of two
/// from 1 to 512) and its neighbours: the formulas of the column `D` of `S1`, in the UNO grammar.
fn formulas_over_hidden_rows() -> Vec<String> {
    let mut formulas: Vec<String> = Vec::new();
    for code in (1..=11).chain(101..=111) {
        formulas.push(format!("=SUBTOTAL({code};A2:A11)"));
    }
    for option in 0..=7 {
        for call in [
            "AGGREGATE(9;{};A2:A11)",
            "AGGREGATE(4;{};A2:A11)",
            "AGGREGATE(12;{};A2:A11)",
            "AGGREGATE(14;{};A2:A11;8)",
            "AGGREGATE(15;{};A2:A11;3)",
            "AGGREGATE(9;{};A2:A11*1)",
            "AGGREGATE(14;{};A2:A11*1;8)",
            "AGGREGATE(9;{};A2:A5;A7:A11)",
            "AGGREGATE(9;{};$S1.A2:$S2.A11)",
            "AGGREGATE(9;{};$S3.A1:A5)",
            "AGGREGATE(14;{};$S3.A1:A5;1)",
            "AGGREGATE(9;{};F2:F8)",
            "AGGREGATE(14;{};F2:F8;5)",
        ] {
            formulas.push(format!("={}", call.replace("{}", &option.to_string())));
        }
    }
    for text in [
        "SUBTOTAL(109;A2:A5;A7:A11)",
        "SUBTOTAL(9;A2:A5;A7:A11)",
        "SUBTOTAL(109;$S1.A2:$S2.A11)",
        "SUBTOTAL(9;$S1.A2:$S2.A11)",
        "SUBTOTAL(109;$S2.A2:A11)",
        "SUBTOTAL(109;A3)",
        "SUBTOTAL(109;A4)",
        "SUBTOTAL(109;A3:C3)",
        "SUBTOTAL(109;1000;A2:A11)",
        "SUBTOTAL(109;$S3.A1:A5)",
        "SUBTOTAL(9;$S3.A1:A5)",
        "SUBTOTAL(103;$S3.A1:A5)",
        "SUBTOTAL(102;$S3.A1:A5)",
        "SUBTOTAL(109;F2:F8)",
        "SUBTOTAL(9;F2:F8)",
        "SUBTOTAL(2;F2:F8)",
        "SUBTOTAL(3;F2:F8)",
        "SUM(F2:F8)",
        "SUM(A2:A11)",
        "D2+1",
        "D24+D2",
    ] {
        formulas.push(format!("={text}"));
    }
    formulas
}

/// The case of `formulas_over_hidden_rows` with `ops` applied, and the cells that hold the
/// formulas.
fn hidden_rows_case(ops: Vec<Op>) -> Result<(Case, Vec<String>), Box<dyn std::error::Error>> {
    let power = |row: usize| CellInput::Number(f64::from(1_u32 << row.min(31)));
    let mut first: Vec<(String, CellInput)> =
        vec![("A1".to_owned(), CellInput::Text("h".to_owned()))];
    let mut second = first.clone();
    for row in 0..10 {
        first.push((format!("A{}", row + 2), power(row)));
        second.push((format!("A{}", row + 2), power(row)));
    }
    first.push(("F2".to_owned(), CellInput::Number(1000.0)));
    for (row, text) in [
        (3, "=SUBTOTAL(9;A2:A3)"),
        (4, "=AGGREGATE(9;4;A2:A3)"),
        (5, "=SUM(A2:A3)"),
        (6, "=A2+A3"),
        (7, "=1+SUBTOTAL(9;A2:A3)"),
        (8, "=F3+1"),
    ] {
        first.push((format!("F{row}"), formula(text)));
    }
    let third: Vec<(String, CellInput)> = vec![
        ("A1".to_owned(), CellInput::Number(1.0)),
        ("A2".to_owned(), formula("=1/0")),
        ("A3".to_owned(), CellInput::Number(4.0)),
        ("A4".to_owned(), CellInput::Number(8.0)),
        ("A5".to_owned(), CellInput::Text("t".to_owned())),
    ];
    let mut cells = Vec::new();
    for (index, text) in formulas_over_hidden_rows().into_iter().enumerate() {
        let address = format!("D{}", index + 2);
        first.push((address.clone(), formula(&text)));
        cells.push(address);
    }
    let owned = |name: &str, list: &[(String, CellInput)]| {
        let borrowed: Vec<(&str, CellInput)> = list
            .iter()
            .map(|(address, content)| (address.as_str(), content.clone()))
            .collect();
        sheet(name, &borrowed)
    };
    let last = cells.last().cloned().ok_or("no formulas")?;
    let case = Case {
        name: "hidden_rows_formulas".to_owned(),
        sheets: vec![
            owned("S1", &first),
            owned("S2", &second),
            owned("S3", &third),
        ],
        ops,
        reads: vec![read("S1", &format!("D2:{last}")), read("S1", "F2:F8")],
    };
    Ok((case, cells))
}

fn recalculated_in(workbook: &mut Workbook, all: bool) {
    sheetrs_calc::recalculate(
        workbook,
        sheetrs_calc::Options {
            now: sheetrs_calc::Clock::Fixed(45_000.0),
            all,
        },
    )
    .expect("the formulas calculate");
}

/// The workbook of `hidden_rows_case` with its formulas in the grammar of XLSX, all calculated.
fn calculated_for_hidden_rows(workbook: &mut Workbook) {
    let patched: Vec<(usize, CellPos, String)> = workbook
        .sheets()
        .enumerate()
        .flat_map(|(index, view)| {
            view.cells()
                .filter_map(|(pos, cell)| match cell.to_cell().formula {
                    Some(Formula::Text(text)) => Some((index, pos, text)),
                    _ => None,
                })
                .collect::<Vec<_>>()
        })
        .collect();
    for (index, pos, text) in patched {
        let text = text
            .replace("AGGREGATE(", "_xlfn.AGGREGATE(")
            .replace("S1!A2:S2!A11", "S1:S2!A2:A11");
        workbook
            .set_formula_text(index, pos, &text, false)
            .expect("the sheet is there");
    }
    recalculated_in(workbook, true);
}

fn hide_rows_in_the_sheets() -> (Vec<Op>, Vec<Operation>) {
    let hide = |sheet: &str, rows: &str| Op::HideRows {
        sheet: sheet.to_owned(),
        rows: rows.to_owned(),
    };
    let model = |sheet: &str, first: u32, count: u32| ops::hide_rows(sheet, first..first + count);
    (
        vec![hide("S1", "4:5"), hide("S2", "2:3"), hide("S3", "2")],
        vec![model("S1", 3, 2), model("S2", 1, 2), model("S3", 1, 1)],
    )
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn subtotal_aggregate_skip_hidden_rows() -> TestResult {
    let (mut ops, operations) = hide_rows_in_the_sheets();
    ops.push(Op::RecalculateHard);
    let (case, _) = hidden_rows_case(ops)?;
    let (found, _, _) = compare(
        case,
        calculated_for_hidden_rows,
        &operations,
        |workbook| recalculated_in(workbook, true),
        &[],
        true,
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// The cells that the oracle calculates after the rows are hidden, and then after `more` is done, against the ones
/// that the model calculates.
fn differences_in_hidden_rows(
    more: Vec<Op>,
    more_operations: Vec<Operation>,
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    // The oracle calculates only what it marked, as `calculate` does; the model, only what the
    // operations marked.
    let (mut ops, mut operations) = hide_rows_in_the_sheets();
    ops.extend(more);
    operations.extend(more_operations);
    let (case, _) = hidden_rows_case(ops)?;
    let (found, _, _) = compare(
        case,
        calculated_for_hidden_rows,
        &operations,
        |workbook| recalculated_in(workbook, false),
        &[],
        true,
    )?;
    Ok(found)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn hiding_rows_recalculates_same_formulas() -> TestResult {
    let found = differences_in_hidden_rows(vec![Op::Recalculate], Vec::new())?;
    assert!(found.is_empty(), "after hiding:\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn showing_a_row_again_recalculates_same_formulas() -> TestResult {
    let found = differences_in_hidden_rows(
        vec![
            Op::Recalculate,
            Op::ShowRows {
                sheet: "S1".to_owned(),
                rows: "5".to_owned(),
            },
            Op::Recalculate,
        ],
        vec![ops::show_rows("S1", 4..5)],
    )?;
    assert!(found.is_empty(), "after showing:\n{}", found.join("\n"));
    Ok(())
}

/// A copy or a cut of several areas of a sheet: the oracle selects them all, and the model gets one
/// reference for each. A step that `refused` is one that the oracle does not do and the model
/// refuses.
fn areas_step(
    cut: bool,
    sheet: &str,
    ranges: &[&str],
    refused: bool,
) -> Result<Clip, Box<dyn std::error::Error>> {
    let references = ranges
        .iter()
        .map(|range| Ok(sheetrs_ops::Refs::One(clip_reference(sheet, range)?)))
        .collect::<Result<Vec<_>, Box<dyn std::error::Error>>>()?;
    let (sheet, range) = (sheet.to_owned(), ranges.join(","));
    let target = sheetrs_ops::Refs::Many(references);
    Ok(if cut {
        Clip {
            oracle: Op::Cut { sheet, range },
            model: Operation::Cut { target },
            refused,
        }
    } else {
        Clip {
            oracle: Op::Copy { sheet, range },
            model: Operation::Copy { target },
            refused,
        }
    })
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn several_areas_make_one_block() -> TestResult {
    let cells = block_cells();
    let reads = [("S1", "A1:G17")];
    let scenario = |name: &'static str, steps: Vec<Clip>| {
        Scenario::new(name, clip_sheets(&cells), steps, &reads)
    };
    // Areas that cover the same rows go side by side, and the formulas are their values.
    let mut beside = scenario(
        "areas_beside",
        vec![
            areas_step(false, "S1", &["A1:A3", "C1:C3"], false)?,
            paste_step("S1", "A12")?,
        ],
    );
    beside.backgrounds = vec![("S1", "A1", 7), ("S1", "C2", 9)];
    // Areas that cover the same columns go one under the other.
    let below = scenario(
        "areas_below",
        vec![
            areas_step(false, "S1", &["A1:C1", "A3:C3"], false)?,
            paste_step("S1", "A12")?,
        ],
    );
    // The order of the references does not matter: the areas keep the order of the sheet.
    let reversed = scenario(
        "areas_reversed",
        vec![
            areas_step(false, "S1", &["C1:C3", "A1:A3"], false)?,
            paste_step("S1", "A12")?,
        ],
    );
    // References that touch or overlap are one area, an ordinary copy that keeps the formulas.
    let touching = scenario(
        "areas_touching",
        vec![
            areas_step(false, "S1", &["A1:A3", "B1:B3"], false)?,
            paste_step("S1", "A12")?,
        ],
    );
    let overlapping = scenario(
        "areas_overlapping",
        vec![
            areas_step(false, "S1", &["A1:B3", "B1:C3"], false)?,
            paste_step("S1", "A12")?,
        ],
    );
    // Areas that cover neither the same rows nor the same columns are refused, and the clipboard
    // keeps what it held.
    let misaligned = scenario(
        "areas_misaligned",
        vec![
            copy_step("S1", "A1")?,
            areas_step(false, "S1", &["A1:B2", "D5:E7"], true)?,
            paste_step("S1", "A12")?,
        ],
    );
    let heights = scenario(
        "areas_of_other_heights",
        vec![
            copy_step("S1", "A1")?,
            areas_step(false, "S1", &["A1:A3", "C1:C2"], true)?,
            paste_step("S1", "A12")?,
        ],
    );
    // Several areas are not cut; one area made of references that touch is.
    let cut_several = scenario(
        "cut_several_areas",
        vec![
            copy_step("S1", "A1")?,
            areas_step(true, "S1", &["A1:A3", "C1:C3"], true)?,
            paste_step("S1", "A12")?,
        ],
    );
    let cut_touching = scenario(
        "cut_touching_areas",
        vec![
            areas_step(true, "S1", &["A1:A2", "B1:B2"], false)?,
            paste_step("S1", "A12")?,
        ],
    );
    let found = clipboard_differences(vec![
        beside,
        below,
        reversed,
        touching,
        overlapping,
        misaligned,
        heights,
        cut_several,
        cut_touching,
    ])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_range_that_names_its_sheet_twice_follows_a_cut() -> TestResult {
    let case = Case {
        name: "repeated_sheet_cut".to_owned(),
        sheets: vec![
            sheet(
                "Data",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("B2", CellInput::Number(2.0)),
                    ("H1", formula("=SUM($Data.A1:$Data.B2)")),
                ],
            ),
            sheet("Other", &[("A1", formula("=SUM($Data.A1:$Data.B2)"))]),
        ],
        ops: vec![
            Op::Cut {
                sheet: "Data".to_owned(),
                range: "A1:B2".to_owned(),
            },
            Op::Paste {
                sheet: "Data".to_owned(),
                cell: "D3".to_owned(),
            },
        ],
        reads: vec![read("Data", "H1:H1"), read("Other", "A1:A1")],
    };
    let found = differences(
        case,
        &[
            Operation::Cut {
                target: (cells_ref("Data", "A1", "B2")?).into(),
            },
            Operation::Paste {
                target: (cells_ref("Data", "D3", "D3")?).into(),
            },
        ],
        &[],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn ranges_of_sheets_cover_the_sheets_between_their_ends_after_moves() -> TestResult {
    let sheets = || {
        vec![
            sheet("Sa", &[("A1", CellInput::Number(1.0))]),
            sheet("Sb", &[("A1", CellInput::Number(10.0))]),
            sheet("Sc", &[("A1", CellInput::Number(100.0))]),
            sheet("Sd", &[("A1", CellInput::Number(1000.0))]),
            sheet(
                "F",
                &[
                    ("A1", formula("=SUM($Sa.A1:$Sc.A1)")),
                    ("A2", formula("=SUM($Sb.A1:$Sd.A1)")),
                ],
            ),
        ]
    };
    let moved = |sheet: &str, position: u32| {
        (
            Op::MoveSheet {
                sheet: sheet.to_owned(),
                position,
            },
            Operation::MoveSheet {
                sheet: sheet.to_owned(),
                position: usize::try_from(position).unwrap_or(usize::MAX),
            },
        )
    };
    let copied = |sheet: &str, position: u32| {
        (
            Op::DuplicateSheet {
                sheet: sheet.to_owned(),
                name: Some("Copy".to_owned()),
                position,
            },
            Operation::DuplicateSheet {
                sheet: sheet.to_owned(),
                name: Some("Copy".to_owned()),
                position: usize::try_from(position).unwrap_or(usize::MAX),
            },
        )
    };
    let scenarios = [
        ("into_the_range", vec![moved("Sd", 1)]),
        ("out_of_the_range", vec![moved("Sb", 4)]),
        ("last_end_before_the_first", vec![moved("Sc", 0)]),
        ("first_end_after_the_last", vec![moved("Sa", 3)]),
        ("copy_inside", vec![copied("Sd", 1)]),
        ("copy_of_an_end_beside_it", vec![copied("Sc", 3)]),
        ("formula_sheet_inside", vec![moved("F", 1)]),
        (
            "added_inside",
            vec![(
                Op::AddSheet {
                    name: "N".to_owned(),
                    position: 1,
                },
                Operation::AddSheet {
                    name: "N".to_owned(),
                    position: 1,
                },
            )],
        ),
    ];
    let mut found = Vec::new();
    for (label, steps) in scenarios {
        let (ops, operations): (Vec<Op>, Vec<Operation>) = steps.into_iter().unzip();
        let mut ops = ops;
        ops.push(Op::RecalculateHard);
        let case = Case {
            name: format!("ranges_of_sheets_{label}"),
            sheets: sheets(),
            ops,
            reads: vec![read("F", "A1:A2")],
        };
        let (differences, _, _) = compare(case, |_| {}, &operations, calculated_all, &[], true)?;
        found.extend(
            differences
                .into_iter()
                .map(|difference| format!("{label}: {difference}")),
        );
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// The cells that the searches with patterns look at: texts with the characters of the patterns,
/// letters that fold to others, formulas and a number.
fn pattern_sheet() -> SheetSpec {
    let text = |value: &str| CellInput::Text(value.to_owned());
    sheet(
        "S1",
        &[
            ("A1", text("abc")),
            ("A2", text("xabcx")),
            ("A3", text("a.c")),
            ("A4", text("a*c")),
            ("A5", text("Straße")),
            ("B1", text("ab")),
            ("B2", text("aXc")),
            ("B3", formula("=\"ab\"&\"c\"")),
            ("B4", formula("=1+2")),
            ("B5", CellInput::Number(12.0)),
            ("C1", text("STRASSE")),
            ("C2", text("a?c")),
            ("C3", text("abcabc")),
            ("C4", text("a\\c")),
            ("C5", text("a\nc")),
        ],
    )
}

/// A search of the oracle over `A1:C5` of [`pattern_sheet`], and the same search of the model.
struct PatternSearch {
    text: &'static str,
    syntax: sheetrs_ops::Syntax,
    matching: sheetrs_ops::Matching,
    case_sensitive: bool,
    by_row: bool,
    look_in: sheetrs_ops::SearchIn,
}

impl PatternSearch {
    const fn new(text: &'static str, syntax: sheetrs_ops::Syntax) -> Self {
        Self {
            text,
            syntax,
            matching: sheetrs_ops::Matching::Contains,
            case_sensitive: false,
            by_row: false,
            look_in: sheetrs_ops::SearchIn::Values,
        }
    }

    fn options(&self) -> sheetrs_testkit::case::SearchOptions {
        sheetrs_testkit::case::SearchOptions {
            syntax: match self.syntax {
                sheetrs_ops::Syntax::Text => sheetrs_testkit::case::SearchSyntax::Text,
                sheetrs_ops::Syntax::Wildcards => sheetrs_testkit::case::SearchSyntax::Wildcards,
                sheetrs_ops::Syntax::Regex => sheetrs_testkit::case::SearchSyntax::Regex,
            },
            by_row: self.by_row,
            filtered: false,
        }
    }

    fn search(&self) -> sheetrs_ops::Search {
        sheetrs_ops::Search {
            text: self.text.to_owned(),
            syntax: self.syntax,
            matching: self.matching,
            case_sensitive: self.case_sensitive,
            by_row: self.by_row,
            look_in: self.look_in,
            filtered_rows: false,
        }
    }
}

/// The range that the searches with patterns cover.
fn pattern_range() -> sheetrs_ops::Reference {
    sheetrs_ops::Reference::Cells(sheetrs_ops::CellsRef {
        sheet: "S1".to_owned(),
        first: CellPos { row: 0, col: 0 },
        last: CellPos { row: 4, col: 2 },
    })
}

/// The searches that [`finding_gives_the_cells_in_the_order_of_the_oracle`] compares.
fn pattern_searches() -> Vec<PatternSearch> {
    use sheetrs_ops::Syntax::{Regex, Text, Wildcards};
    vec![
        PatternSearch::new("(abc)\\1", Regex),
        PatternSearch::new("(?<g>abc)\\k<g>", Regex),
        PatternSearch::new("ab(?=c)", Regex),
        PatternSearch::new("ab(?!c)", Regex),
        PatternSearch::new("(?<=x)abc", Regex),
        PatternSearch::new("(?<!x)abc", Regex),
        PatternSearch::new("a++b", Regex),
        PatternSearch::new("(?>a|ab)c", Regex),
        PatternSearch::new("[[:upper:]]{3}", Regex),
        PatternSearch::new("\\babc\\b", Regex),
        PatternSearch::new("\\Qa.c\\E", Regex),
        PatternSearch::new("\\p{Lu}{2}", Regex),
        PatternSearch::new("a\\x{2E}c", Regex),
        PatternSearch::new("(?i:ABC)", Regex),
        PatternSearch::new("a[^b]c$", Regex),
        PatternSearch::new("\\d+", Regex),
        PatternSearch::new("\\s", Regex),
        PatternSearch::new("(a)(?:b)\\1?", Regex),
        PatternSearch::new("\\Aab", Regex),
        PatternSearch::new("c\\Z", Regex),
        PatternSearch::new("abc", Text),
        PatternSearch {
            matching: sheetrs_ops::Matching::Whole,
            ..PatternSearch::new("abc", Text)
        },
        PatternSearch {
            by_row: true,
            ..PatternSearch::new("a", Text)
        },
        PatternSearch::new("ss", Text),
        PatternSearch::new("ß", Text),
        PatternSearch {
            case_sensitive: true,
            ..PatternSearch::new("SS", Text)
        },
        PatternSearch::new("a.c", Text),
        PatternSearch::new("a.c", Regex),
        PatternSearch {
            by_row: true,
            ..PatternSearch::new("a.c", Regex)
        },
        PatternSearch {
            matching: sheetrs_ops::Matching::Whole,
            ..PatternSearch::new("a.c", Regex)
        },
        PatternSearch {
            matching: sheetrs_ops::Matching::Whole,
            ..PatternSearch::new("a|abc", Regex)
        },
        PatternSearch {
            case_sensitive: true,
            ..PatternSearch::new("A.C", Regex)
        },
        PatternSearch::new("^ab$", Regex),
        PatternSearch::new("x*", Regex),
        PatternSearch::new("[", Regex),
        PatternSearch::new("a?c", Wildcards),
        PatternSearch::new("a*c", Wildcards),
        PatternSearch::new("a\\*c", Wildcards),
        PatternSearch::new("a\\?c", Wildcards),
        PatternSearch::new("a\\\\c", Wildcards),
        PatternSearch {
            matching: sheetrs_ops::Matching::Whole,
            ..PatternSearch::new("a*", Wildcards)
        },
        PatternSearch {
            look_in: sheetrs_ops::SearchIn::Formulas,
            ..PatternSearch::new("abc", Text)
        },
        PatternSearch {
            look_in: sheetrs_ops::SearchIn::Formulas,
            ..PatternSearch::new("^=", Regex)
        },
        PatternSearch {
            look_in: sheetrs_ops::SearchIn::Formulas,
            ..PatternSearch::new("\"c\"", Text)
        },
        PatternSearch {
            look_in: sheetrs_ops::SearchIn::Formulas,
            ..PatternSearch::new("1", Text)
        },
        PatternSearch::new("3", Text),
        PatternSearch {
            matching: sheetrs_ops::Matching::Whole,
            ..PatternSearch::new("Stra?e", Wildcards)
        },
        PatternSearch::new("s", Text),
    ]
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_regex_function_reads_the_expressions_of_the_oracle() -> TestResult {
    let formulas = [
        "=REGEX(\"abcabc\";\"(abc)\\1\")",
        "=REGEX(\"abcabd\";\"ab(?=d)\")",
        "=REGEX(\"xabc abc\";\"(?<!x)abc\";\"-\";\"g\")",
        "=REGEX(\"a.c abc\";\"\\Qa.c\\E\";\"-\";\"g\")",
        "=REGEX(\"aaab\";\"a++a\")",
        "=REGEX(\"abab\";\"(?<g>ab)\\k<g>\";\"$1\")",
        "=REGEX(\"Ab\";\"(?i)ab\")",
        "=REGEX(\"abc1\";\"c\\Z\")",
        "=REGEX(\"abc\";\"(\")",
    ];
    let cells: Vec<(String, CellInput)> = formulas
        .iter()
        .enumerate()
        .map(|(row, text)| (format!("A{}", row + 1), formula(text)))
        .collect();
    let held: Vec<(&str, CellInput)> = cells
        .iter()
        .map(|(name, input)| (name.as_str(), input.clone()))
        .collect();
    let case = Case {
        name: "regex".to_owned(),
        sheets: vec![sheet("S1", &held)],
        ops: Vec::new(),
        reads: vec![read("S1", "A1:A9")],
    };
    let mut workbook = workbook_of(&case, &[])?;
    let index = workbook.find_sheet_position("S1").ok_or("the sheet S1")?;
    for (row, text) in formulas.iter().enumerate() {
        // XLSX writes the function with its prefix, which the oracle's API does not take.
        let prefixed = text[1..].replacen("REGEX", "_xlfn.ORG.LIBREOFFICE.REGEX", 1);
        let prefixed = format!("={}", prefixed.replace(';', ","));
        workbook.set_formula_text(index, at(&format!("A{}", row + 1))?, &prefixed, true)?;
    }
    calculated_all(&mut workbook);
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    let mut found = Vec::new();
    for (row, line) in observed.reads[0].cells.iter().enumerate() {
        let pos = CellPos {
            row: u32::try_from(row)?,
            col: 0,
        };
        let ours = shown(&workbook, "S1", pos);
        if !values_match(&line[0], &ours) {
            found.push(format!(
                "{}: oracle {:?}, ours {ours:?}",
                formulas[row], line[0]
            ));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn finding_gives_the_cells_in_the_order_of_the_oracle() -> TestResult {
    let searches = pattern_searches();
    let case = Case {
        name: "find_patterns".to_owned(),
        sheets: vec![pattern_sheet()],
        ops: searches
            .iter()
            .map(|search| Op::Find {
                sheet: "S1".to_owned(),
                range: "A1:C5".to_owned(),
                search: search.text.to_owned(),
                case_sensitive: search.case_sensitive,
                whole_cell: search.matching == sheetrs_ops::Matching::Whole,
                values: search.look_in == sheetrs_ops::SearchIn::Values,
                options: search.options(),
            })
            .collect(),
        reads: Vec::new(),
    };
    let mut workbook = workbook_of(&case, &[])?;
    calculated_all(&mut workbook);
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    let mut found = Vec::new();
    for (search, oracle_cells) in searches.iter().zip(&observed.found) {
        let ours: Vec<String> = sheetrs_ops::find(&workbook, &[pattern_range()], &search.search())?
            .iter()
            .map(|cell| format!("{}{}", column_letters(cell.first.col), cell.first.row + 1))
            .collect();
        if &ours != oracle_cells {
            found.push(format!(
                "{:?} {:?}: oracle {oracle_cells:?}, ours {ours:?}",
                search.text, search.syntax
            ));
        }
    }
    assert_eq!(observed.found.len(), searches.len());
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn replacing_with_patterns_writes_what_the_oracle_writes() -> TestResult {
    use sheetrs_ops::Syntax::{Regex, Text, Wildcards};
    let replacements = [
        (PatternSearch::new("(a)(b)", Regex), "$2$1"),
        (PatternSearch::new("ab", Regex), "[&]"),
        (PatternSearch::new("ab", Text), "[&]"),
        (PatternSearch::new("a(.)c", Regex), "$0|$1|$9|$10"),
        (PatternSearch::new("b", Regex), "\\n\\t\\&\\$\\\\&$$\\x$"),
        (PatternSearch::new("x*", Regex), "Y"),
        (PatternSearch::new("c$", Regex), "E"),
        (PatternSearch::new("a?c", Wildcards), "<&>$1"),
        (PatternSearch::new("a*", Wildcards), "W"),
        (PatternSearch::new("ss", Text), "s"),
        (PatternSearch::new("s", Text), "x"),
        (
            PatternSearch {
                look_in: sheetrs_ops::SearchIn::Formulas,
                ..PatternSearch::new("^=", Regex)
            },
            "",
        ),
        (
            PatternSearch {
                look_in: sheetrs_ops::SearchIn::Formulas,
                ..PatternSearch::new("\"(.)\"$", Regex)
            },
            "\"$1$1\"",
        ),
    ];
    let mut found = Vec::new();
    for (index, (search, replacement)) in replacements.iter().enumerate() {
        let case = Case {
            name: format!("replace_patterns_{index}"),
            sheets: vec![pattern_sheet()],
            ops: vec![
                Op::FindReplace {
                    sheet: "S1".to_owned(),
                    range: "A1:C5".to_owned(),
                    search: search.text.to_owned(),
                    replace: (*replacement).to_owned(),
                    case_sensitive: search.case_sensitive,
                    whole_cell: search.matching == sheetrs_ops::Matching::Whole,
                    values: search.look_in == sheetrs_ops::SearchIn::Values,
                    options: search.options(),
                },
                Op::Recalculate,
            ],
            reads: vec![read("S1", "A1:C5")],
        };
        found.extend(
            differences_with(
                case,
                calculated_all,
                &[Operation::FindReplace {
                    within: pattern_range().into(),
                    search: search.search(),
                    replacement: (*replacement).to_owned(),
                }],
                recalculated,
                &[],
            )?
            .into_iter()
            .map(|difference| format!("{:?} -> {replacement:?}: {difference}", search.text)),
        );
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn replacing_leaves_out_filtered_rows_unless_asked() -> TestResult {
    let text = |value: &str| CellInput::Text(value.to_owned());
    let mut found = Vec::new();
    for filtered in [false, true] {
        let case = Case {
            name: format!("replace_filtered_{filtered}"),
            sheets: vec![sheet(
                "S1",
                &[
                    ("A1", text("h")),
                    ("B1", text("n")),
                    ("A2", text("x2")),
                    ("B2", CellInput::Number(5.0)),
                    ("A3", text("x3")),
                    ("B3", CellInput::Number(1.0)),
                    ("A4", text("x4")),
                    ("B4", CellInput::Number(5.0)),
                    ("A5", text("x5")),
                    ("B5", CellInput::Number(5.0)),
                ],
            )],
            ops: vec![
                Op::FilterRows {
                    sheet: "S1".to_owned(),
                    range: "A1:B5".to_owned(),
                    column: 1,
                    above: 2.0,
                },
                Op::HideRows {
                    sheet: "S1".to_owned(),
                    rows: "4".to_owned(),
                },
                Op::FindReplace {
                    sheet: "S1".to_owned(),
                    range: "A1:B5".to_owned(),
                    search: "x".to_owned(),
                    replace: "y".to_owned(),
                    case_sensitive: false,
                    whole_cell: false,
                    values: true,
                    options: sheetrs_testkit::case::SearchOptions {
                        filtered,
                        ..sheetrs_testkit::case::SearchOptions::default()
                    },
                },
            ],
            reads: vec![read("S1", "A1:B5")],
        };
        let hidden = |visibility| LineAttrs {
            visibility,
            ..LineAttrs::default()
        };
        found.extend(differences_with(
            case,
            |workbook| {
                let rows = [(2, LineVisibility::Filtered), (3, LineVisibility::Hidden)];
                for (row, visibility) in rows {
                    workbook
                        .replace_row_attrs(0, row, row, &hidden(visibility))
                        .expect("the sheet is there");
                }
            },
            &[Operation::FindReplace {
                within: sheetrs_ops::Reference::Cells(sheetrs_ops::CellsRef {
                    sheet: "S1".to_owned(),
                    first: CellPos { row: 0, col: 0 },
                    last: CellPos { row: 4, col: 1 },
                })
                .into(),
                search: sheetrs_ops::Search {
                    filtered_rows: filtered,
                    ..PatternSearch::new("x", sheetrs_ops::Syntax::Text).search()
                },
                replacement: "y".to_owned(),
            }],
            |_| {},
            &[],
        )?);
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn several_areas_paste_once_into_a_larger_range() -> TestResult {
    let cells = block_cells();
    let reads = [("S1", "A1:H20")];
    let mut scenarios = Vec::new();
    for (name, references, target) in [
        (
            "areas_beside_into_a_multiple",
            ["A1:A2", "C1:C2"],
            "A12:D15",
        ),
        (
            "areas_beside_into_a_non_multiple",
            ["A1:A2", "C1:C2"],
            "A12:E16",
        ),
        (
            "areas_beside_into_a_wider_range",
            ["A1:A2", "C1:C2"],
            "A12:F12",
        ),
        (
            "areas_below_into_a_taller_range",
            ["A1:B1", "A3:B3"],
            "A12:A17",
        ),
        (
            "areas_below_into_a_smaller_range",
            ["A1:B1", "A3:B3"],
            "A12",
        ),
    ] {
        scenarios.push(Scenario::new(
            name,
            clip_sheets(&cells),
            vec![
                areas_step(false, "S1", &references, false)?,
                paste_step("S1", target)?,
            ],
            &reads,
        ));
    }
    let found = clipboard_differences(scenarios)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// A replacement that leaves in a constant a formula that cannot be read types it as a formula.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_replacement_types_an_unreadable_text_as_a_formula() -> TestResult {
    let texts = [
        "qSUM(1+",
        "qsum(B1+C1*",
        "q1+*2",
        "qSUM($S1.B1;2+",
        "qS1.B1:S1.B2",
        "q#REF!+",
        "qA1!B1",
        "qS1!A1",
        "qSUM(SUM(1+*",
        "q1,2",
        "qSUM(1,2)+",
    ];
    let addresses = [
        "A1", "A2", "A3", "A4", "A5", "A6", "A7", "A8", "A9", "A10", "A11",
    ];
    let cells: Vec<(&str, CellInput)> = addresses
        .iter()
        .zip(texts)
        .map(|(at, text)| (*at, CellInput::Text(text.to_owned())))
        .collect();
    let case = Case {
        name: "typed_unreadable".to_owned(),
        sheets: vec![sheet("S1", &cells)],
        ops: vec![
            Op::FindReplace {
                sheet: "S1".to_owned(),
                range: "A1:B11".to_owned(),
                search: "q".to_owned(),
                replace: "=".to_owned(),
                case_sensitive: false,
                whole_cell: false,
                values: true,
                options: sheetrs_testkit::case::SearchOptions::default(),
            },
            Op::Recalculate,
        ],
        reads: vec![read("S1", "A1:A11")],
    };
    let mut workbook = workbook_of(&case, &[])?;
    let mut operation = replace_in_model("q", "=", sheetrs_ops::SearchIn::Values);
    if let Operation::FindReplace { within, .. } = &mut operation {
        *within = sheetrs_ops::CellsRef {
            sheet: "S1".to_owned(),
            first: at("A1")?,
            last: at("A11")?,
        }
        .into();
    }
    apply(&mut workbook, &operation)?;
    recalculated(&mut workbook);
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    let text_of = |cell: &CellValue| match cell {
        CellValue::Error { text, .. } => Some(text.clone()),
        _ => None,
    };
    for (line, address) in observed.reads[0].cells.iter().zip(addresses) {
        let pos = at(address)?;
        let is_formula = workbook
            .sheet("S1")
            .and_then(|view| view.get(pos))
            .is_some_and(|cell| cell.formula.is_some());
        assert!(is_formula, "{address}");
        assert_eq!(
            text_of(&shown(&workbook, "S1", pos)),
            text_of(&line[0]),
            "{address}"
        );
    }
    Ok(())
}

/// Names of the workbook and of sheets, ranges and other expressions: the name, the sheet it
/// belongs to, what the oracle is given and what the model holds.
const NAMES_OF_LINES: &[(&str, Option<&str>, &str, &str)] = &[
    ("G", None, "SUM($S1.$A$2:$A$4)+1", "SUM(S1!$A$2:$A$4)+1"),
    ("L", Some("S1"), "$S1.$A$3", "S1!$A$3"),
    ("M", Some("S2"), "$S1.$B$3:$C$4", "S1!$B$3:$C$4"),
    ("K", None, "10*2", "10*2"),
    ("W", Some("S1"), "$S1.$A$3:$AMJ$3", "S1!$A$3:$AMJ$3"),
];

/// `expression` with each reference that has lost a coordinate written `#ref!` alone: the model
/// has no form that keeps the others.
fn with_lost_references_whole(expression: &str) -> String {
    expression
        .split_inclusive(['(', ')', '+', '*', ','])
        .map(|piece| {
            let body = piece.trim_end_matches(['(', ')', '+', '*', ',']);
            if body.contains("#ref!") {
                format!("#ref!{}", &piece[body.len()..])
            } else {
                piece.to_owned()
            }
        })
        .collect()
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn names_of_sheets_and_expressions_follow_the_lines_as_in_the_oracle() -> TestResult {
    let lines = [
        (
            Op::AddRows {
                sheet: "S1".to_owned(),
                rows: "3".to_owned(),
            },
            ops::insert_rows("S1", 2..3),
        ),
        (
            Op::DeleteRows {
                sheet: "S1".to_owned(),
                rows: "3".to_owned(),
            },
            ops::delete_rows("S1", 2..3),
        ),
        (
            Op::AddColumns {
                sheet: "S1".to_owned(),
                columns: "A".to_owned(),
            },
            ops::insert_columns("S1", 0..1),
        ),
        (
            Op::DeleteColumns {
                sheet: "S1".to_owned(),
                columns: "A".to_owned(),
            },
            ops::delete_columns("S1", 0..1),
        ),
    ];
    let mut differences = Vec::new();
    for (op, operation) in lines {
        let case = Case {
            name: "names_of_lines".to_owned(),
            sheets: lettered_sheets(),
            ops: NAMES_OF_LINES
                .iter()
                .map(|(name, sheet, oracle, _)| add_name(name, oracle, *sheet))
                .chain([op])
                .collect(),
            reads: vec![read("S1", "A1:C3")],
        };
        let mut workbook = workbook_of(&case, &[])?;
        for (name, sheet, _, model) in NAMES_OF_LINES {
            let scope = sheet.and_then(|sheet| {
                sheet_names_of(&workbook)
                    .iter()
                    .position(|name| name == sheet)
            });
            define(&mut workbook, name, scope, model);
        }
        apply(&mut workbook, &operation)?;
        let observed = oracle::run(&[case])?.into_observed()?.remove(0);
        let ours = names_of_model(&workbook);
        let theirs: Vec<(String, String, String)> = names_of_oracle(&observed.named_ranges)
            .into_iter()
            .map(|(scope, name, content)| (scope, name, with_lost_references_whole(&content)))
            .collect();
        if ours != theirs {
            differences.push(format!("{operation:?}\n oracle {theirs:?}\n ours {ours:?}"));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

/// Three sheets and the names whose base cell is on the second: one without sheet, one with its
/// sheet without `$` and one of another sheet.
fn names_based_on_the_second_sheet() -> Result<Workbook, Box<dyn std::error::Error>> {
    let case = Case {
        name: "based_names".to_owned(),
        sheets: vec![sheet("S1", &[]), sheet("S2", &[]), sheet("S3", &[])],
        ops: Vec::new(),
        reads: Vec::new(),
    };
    let mut workbook = workbook_of(&case, &[])?;
    for (name, expression) in [
        ("Bare", "[.$A$1]"),
        ("Relative", "[.A1]"),
        ("Own", "[S2.$A$1]"),
        ("Other", "[$S3.$A$1]"),
    ] {
        workbook.define_name_replacing(sheetrs_core::NamedExpression {
            name: name.to_owned(),
            scope: None,
            expression: expression.to_owned(),
            base: CellPos { row: 1, col: 1 },
            base_sheet: 1,
            hidden: false,
        });
    }
    Ok(workbook)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn names_based_on_a_sheet_follow_it_as_in_the_oracle() -> TestResult {
    let dir = std::path::Path::new(env!("CARGO_TARGET_TMPDIR"));
    let delete = |sheet: &str| {
        (
            Op::DeleteSheet {
                sheet: sheet.to_owned(),
            },
            Operation::delete_sheet(sheet),
        )
    };
    for (index, (op, operation)) in [
        (
            rename_sheet_op("S2", "R"),
            rename_sheet_operation("S2", "R"),
        ),
        delete("S1"),
        delete("S2"),
    ]
    .into_iter()
    .enumerate()
    {
        let path = |kind: &str| dir.join(format!("based_names_{index}_{kind}.ods"));
        let mut bytes = std::io::Cursor::new(Vec::new());
        sheetrs_ods::write(&names_based_on_the_second_sheet()?, &mut bytes)?;
        std::fs::write(path("before"), bytes.get_ref())?;
        let case = Case {
            name: format!("based_names_{index}"),
            sheets: vec![sheet("Dummy", &[])],
            ops: vec![
                Op::Open {
                    path: path("before").display().to_string(),
                    filter: None,
                },
                op,
                Op::SaveAs {
                    format: sheetrs_testkit::case::Format::Ods,
                    path: path("oracle").display().to_string(),
                    filter_options: None,
                },
            ],
            reads: Vec::new(),
        };
        oracle::run(&[case])?.into_observed()?;
        bytes.set_position(0);
        let mut workbook = sheetrs_ods::read(bytes)?;
        apply(&mut workbook, &operation)?;
        sheetrs_ods::write(&workbook, std::fs::File::create(path("model"))?)?;
        assert_eq!(
            ods_texts(&path("model"))?,
            ods_texts(&path("oracle"))?,
            "case {index}"
        );
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_copied_sheet_takes_the_names_based_on_it_as_in_the_oracle() -> TestResult {
    let dir = std::path::Path::new(env!("CARGO_TARGET_TMPDIR"));
    let path = |kind: &str| dir.join(format!("copied_based_names_{kind}.ods"));
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_ods::write(&names_based_on_the_second_sheet()?, &mut bytes)?;
    std::fs::write(path("before"), bytes.get_ref())?;
    let case = Case {
        name: "copied_based_names".to_owned(),
        sheets: vec![sheet("Dummy", &[])],
        ops: vec![
            Op::Open {
                path: path("before").display().to_string(),
                filter: None,
            },
            Op::DuplicateSheet {
                sheet: "S2".to_owned(),
                name: Some("S2_2".to_owned()),
                position: 3,
            },
            Op::SaveAs {
                format: sheetrs_testkit::case::Format::Ods,
                path: path("oracle").display().to_string(),
                filter_options: None,
            },
        ],
        reads: Vec::new(),
    };
    oracle::run(&[case])?.into_observed()?;
    bytes.set_position(0);
    let mut workbook = sheetrs_ods::read(bytes)?;
    apply(
        &mut workbook,
        &Operation::DuplicateSheet {
            sheet: "S2".to_owned(),
            name: Some("S2_2".to_owned()),
            position: 3,
        },
    )?;
    sheetrs_ods::write(&workbook, std::fs::File::create(path("model"))?)?;
    assert_eq!(ods_texts(&path("model"))?, ods_texts(&path("oracle"))?);
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_range_between_names_gives_what_the_oracle_gives() -> TestResult {
    let case = Case {
        name: "range_between_names".to_owned(),
        sheets: vec![sheet(
            "S1",
            &[
                ("A1", number(1.0)),
                ("A2", number(2.0)),
                ("A3", number(3.0)),
                ("A4", number(4.0)),
                ("C1", formula("=SUM(first_one:last_one)")),
                ("C2", formula("=SUM(first_one:some_more)")),
                ("C3", formula("=SUM(first_one:A4)")),
                ("C4", formula("=SUM(A1:last_one)")),
                ("C5", formula("=ROWS(first_one:last_one)")),
                ("C6", formula("=SUM(A1:five)")),
                ("C7", formula("=SUM(five:A1)")),
                ("C8", formula("=ROWS(A1:a_text)")),
                ("C9", formula("=SUM(A1:CHOOSE(1;5))")),
                ("C10", formula("=SUM(A1:IFERROR(5;A3))")),
            ],
        )],
        ops: vec![
            add_name("first_one", "$S1.$A$1", None),
            add_name("last_one", "$S1.$A$3", None),
            add_name("some_more", "$S1.$A$2:$A$4", None),
            add_name("five", "5", None),
            add_name("a_text", "\"x\"", None),
            Op::Recalculate,
        ],
        reads: vec![read("S1", "C1:C10")],
    };
    let (_, _, workbook) = compare(
        case,
        |workbook| {
            define(workbook, "first_one", None, "S1!$A$1");
            define(workbook, "last_one", None, "S1!$A$3");
            define(workbook, "some_more", None, "S1!$A$2:$A$4");
            define(workbook, "five", None, "5");
            define(workbook, "a_text", None, "\"x\"");
            // Typed again now that the names are there, as the office compiles them again.
            for (cell, text) in [
                ("C1", "SUM(first_one:last_one)"),
                ("C2", "SUM(first_one:some_more)"),
                ("C3", "SUM(first_one:A4)"),
                ("C4", "SUM(A1:last_one)"),
                ("C5", "ROWS(first_one:last_one)"),
                ("C6", "SUM(A1:five)"),
                ("C7", "SUM(five:A1)"),
                ("C8", "ROWS(A1:a_text)"),
                ("C9", "SUM(A1:CHOOSE(1,5))"),
                ("C10", "SUM(A1:IFERROR(5,A3))"),
            ] {
                workbook
                    .set_formula_text(0, at(cell).expect("an address"), text, true)
                    .expect("the sheet is there");
            }
        },
        &[],
        calculate,
        &[],
        false,
    )?;
    // The cells hold what the office gives them.
    let invalid = Value::Error(ErrorKind::Other("Err:502".into()));
    let numbers = [6.0, 10.0, 10.0, 6.0, 3.0].map(Value::Number);
    let expected = numbers.into_iter().chain(std::iter::repeat_n(invalid, 5));
    for (row, value) in expected.enumerate() {
        let pos = CellPos {
            row: u32::try_from(row)?,
            col: 2,
        };
        let held = workbook
            .sheet("S1")
            .and_then(|view| view.get(pos))
            .map(|view| view.to_cell().value);
        assert_eq!(held, Some(value), "row {row}");
    }
    Ok(())
}
