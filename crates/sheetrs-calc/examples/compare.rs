//! Compares what a recalculation gives with what `LibreOffice` calculates on load, and prints
//! only counts: `compare <workbook.xlsx or workbook.ods> <values>`, where `values` is the output of
//! `crates/sheetrs-testkit/oracle/dump_values.py` for the same workbook (which needs
//! `LibreOffice`). The environment variable `ROOTS_OUT` names a file for the analysis of the
//! roots of the differences. The output describes private workbooks: it is for reading in the
//! terminal, never for the repository or an issue.

use std::collections::BTreeMap;
use std::fs::{self, File};

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{CellPos, FormulaGrammar, FormulaRef, Value, ValueRef, Workbook};
use sheetrs_formula::ast::{Expr, Function, Kind};
use sheetrs_formula::{Context, Dialect, parse};

fn first_function(expression: &Expr) -> Option<String> {
    match &expression.kind {
        Kind::Call {
            function,
            arguments,
            ..
        } => {
            let own = match function {
                Function::Known(name) | Function::UserDefined(name) | Function::Unknown(name) => {
                    name.clone()
                }
            };
            Some(
                arguments
                    .iter()
                    .find_map(|argument| first_function(&argument.value))
                    .map_or(own.clone(), |inner| format!("{own}>{inner}")),
            )
        }
        Kind::Unary(_, inner) | Kind::Percent(inner, _) | Kind::Group(inner, _) => {
            first_function(inner)
        }
        Kind::Binary { left, right, .. } => first_function(left).or_else(|| first_function(right)),
        _ => None,
    }
}

fn skeleton(expression: &Expr) -> String {
    match &expression.kind {
        Kind::Number(_) => "N".to_owned(),
        Kind::Text(text) => {
            let special = text.chars().any(|c| "*?~<>=".contains(c));
            if special {
                let mut shape = String::from("S:");
                for c in text.chars() {
                    let class = if c.is_alphabetic() {
                        'a'
                    } else if c.is_ascii_digit() {
                        '9'
                    } else {
                        c
                    };
                    if !(shape.ends_with(class) && matches!(class, 'a' | '9')) {
                        shape.push(class);
                    }
                }
                shape
            } else {
                "S".to_owned()
            }
        }
        Kind::Boolean(_) => "B".to_owned(),
        Kind::Error(text) => text.clone(),
        Kind::ReferenceError(_) => "#REF!".to_owned(),
        Kind::Reference(reference) => match &reference.area {
            sheetrs_formula::ast::Area::Range(..) => "Rrange",
            sheetrs_formula::ast::Area::Columns(..) => "Rcolumns",
            sheetrs_formula::ast::Area::Rows(..) => "Rrows",
            sheetrs_formula::ast::Area::Cell(_) => "R",
        }
        .to_owned(),
        Kind::Name { .. } => "n".to_owned(),
        Kind::Missing => String::new(),
        Kind::Call {
            function,
            arguments,
            ..
        } => {
            let name = match function {
                Function::Known(name) | Function::UserDefined(name) | Function::Unknown(name) => {
                    name.as_str()
                }
            };
            let inner: Vec<String> = arguments.iter().map(|a| skeleton(&a.value)).collect();
            format!("{name}({})", inner.join(","))
        }
        Kind::Unary(_, inner) => format!("-{}", skeleton(inner)),
        Kind::Percent(inner, _) => format!("{}%", skeleton(inner)),
        Kind::Group(inner, _) => format!("({})", skeleton(inner)),
        Kind::Binary {
            left,
            operator,
            right,
            ..
        } => format!("{}~{operator:?}~{}", skeleton(left), skeleton(right)),
        Kind::Array(..) => "{}".to_owned(),
    }
}

/// The cells that differ, by sheet and column, with their rows in order.
#[derive(Default)]
struct Different {
    by_column: BTreeMap<(usize, u32), Vec<u32>>,
}

impl Different {
    fn add(&mut self, sheet: usize, pos: CellPos) {
        self.by_column
            .entry((sheet, pos.col))
            .or_default()
            .push(pos.row);
    }

    fn sort(&mut self) {
        for rows in self.by_column.values_mut() {
            rows.sort_unstable();
        }
    }

    /// Whether a cell of the rectangle is one of them.
    fn any_in(&self, area: &sheetrs_formula::Resolved) -> bool {
        self.by_column
            .range((area.sheets.0, area.columns.0)..=(area.sheets.1, area.columns.1))
            .any(|((sheet, column), rows)| {
                (area.sheets.0..=area.sheets.1).contains(sheet)
                    && (area.columns.0..=area.columns.1).contains(column)
                    && rows
                        .get(rows.partition_point(|row| *row < area.rows.0))
                        .is_some_and(|row| *row <= area.rows.1)
            })
    }
}

/// Whether a formula reads a cell that differs.
fn reads_a_different_cell(
    workbook: &Workbook,
    at: (usize, CellPos),
    sheets: &[&str],
    different: &Different,
) -> Option<bool> {
    let expression = expression_at(workbook, at.0, at.1)?;
    let found = sheetrs_formula::precedents(&expression, sheets, at.0, &[]);
    Some(found.iter().any(|area| different.any_in(area)))
}

fn our_value(workbook: &Workbook, sheet: usize, pos: CellPos) -> Option<Value> {
    let view = workbook.sheets().nth(sheet)?;
    let cell = view.get(pos)?;
    Some(match cell.value {
        ValueRef::Empty => Value::Empty,
        ValueRef::Number(n) => Value::Number(n),
        ValueRef::Bool(b) => Value::Bool(b),
        ValueRef::Text(t) => Value::Text(t.into()),
        ValueRef::Error(kind) => Value::Error(kind),
    })
}

fn category(workbook: &Workbook, sheet: usize, pos: CellPos) -> String {
    let names: Vec<&str> = workbook.names().iter().map(|n| n.name.as_str()).collect();
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let Some(view) = workbook.sheets().nth(sheet) else {
        return "no sheet".to_owned();
    };
    let text = match view.get(pos).and_then(|cell| cell.formula) {
        Some(FormulaRef::Text(text)) => Some(text),
        Some(FormulaRef::Shared { index }) => view
            .shared_anchor(index)
            .and_then(|anchor| view.get(anchor))
            .and_then(|anchor| match anchor.formula {
                Some(FormulaRef::Text(text)) => Some(text),
                _ => None,
            }),
        None => None,
    };
    let Some(text) = text else {
        return "no formula".to_owned();
    };
    match parse(
        text,
        Dialect::Ooxml,
        Context {
            names: &names,
            sheets: Some(&sheets),
        },
    ) {
        Ok(expression) => first_function(&expression).unwrap_or_else(|| "operators".to_owned()),
        Err(_) => "unread".to_owned(),
    }
}

/// What the comparison counts.
#[derive(Default)]
struct Tally {
    compared: usize,
    equal: usize,
    /// The numbers counted as equal that differ by no more than the tolerance.
    tolerated: usize,
    kinds: BTreeMap<String, usize>,
    by_function: BTreeMap<String, usize>,
    digits: BTreeMap<&'static str, usize>,
    errors: BTreeMap<String, usize>,
    roots: BTreeMap<String, usize>,
    big_numbers: BTreeMap<String, usize>,
    text_shapes: BTreeMap<String, usize>,
    shapes: BTreeMap<String, usize>,
}

/// Whether `ours` is a number that is the oracle's or its neighbour among the doubles, one unit of
/// the last place: the tolerance of the project, tallied apart because the sums of the oracle are
/// not reproduced to the last place (see `docs/specs/formulas/values.md`).
fn within_tolerance(ours: Option<&Value>, kind: &str, value: &str) -> bool {
    match (ours, kind) {
        (Some(Value::Number(n)), "n") => value.parse::<f64>().is_ok_and(|expected| {
            n.is_sign_negative() == expected.is_sign_negative()
                && n.to_bits().abs_diff(expected.to_bits()) <= 1
        }),
        _ => false,
    }
}

fn same_value(ours: Option<&Value>, kind: &str, value: &str) -> bool {
    match (ours, kind) {
        (Some(Value::Number(n)), "n") => value.parse::<f64>().is_ok_and(|expected| {
            n.to_bits() == expected.to_bits() || (*n == 0.0 && expected == 0.0)
        }),
        (Some(Value::Bool(b)), "n") => value.parse::<f64>().ok() == Some(f64::from(u8::from(*b))),
        (Some(Value::Text(t)), "s") => &**t == value,
        (Some(Value::Error(found)), "e") => found.as_text() == value,
        (Some(Value::Empty), "s") => value.is_empty(),
        _ => false,
    }
}

fn kind_of(value: Option<&Value>) -> &'static str {
    match value {
        Some(Value::Number(_) | Value::EmptyResult) => "number",
        Some(Value::Bool(_)) => "bool",
        Some(Value::Text(_)) => "text",
        Some(Value::Error(_)) => "error",
        Some(Value::Empty) => "empty",
        None => "none",
    }
}

fn expression_at(workbook: &Workbook, sheet: usize, pos: CellPos) -> Option<Expr> {
    let names: Vec<&str> = workbook.names().iter().map(|n| n.name.as_str()).collect();
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let dialect = match workbook.formula_grammar() {
        FormulaGrammar::OpenFormula => Dialect::OpenFormula,
        FormulaGrammar::Ooxml | FormulaGrammar::Native => Dialect::Ooxml,
    };
    let read = |text: &str| {
        let body = match dialect {
            Dialect::Ooxml => text,
            Dialect::OpenFormula => text.strip_prefix("of:=")?,
        };
        parse(
            body,
            dialect,
            Context {
                names: &names,
                sheets: Some(&sheets),
            },
        )
        .ok()
    };
    let view = workbook.sheets().nth(sheet)?;
    match view.get(pos)?.formula? {
        FormulaRef::Text(text) => read(text),
        FormulaRef::Shared { index } => {
            let anchor = view.shared_anchor(index)?;
            let FormulaRef::Text(text) = view.get(anchor)?.formula? else {
                return None;
            };
            Some(sheetrs_formula::shift(
                &read(text)?,
                i64::from(pos.row) - i64::from(anchor.row),
                i64::from(pos.col) - i64::from(anchor.col),
            ))
        }
    }
}

/// Reads back the text that `dump_values.py` writes with `\\`, tab and line feed escaped.
fn unescape(text: &str) -> String {
    let mut result = String::new();
    let mut characters = text.chars();
    while let Some(character) = characters.next() {
        if character != '\\' {
            result.push(character);
            continue;
        }
        match characters.next() {
            Some('n') => result.push('\n'),
            Some('t') => result.push('\t'),
            Some('r') => result.push('\r'),
            Some(other) => result.push(other),
            None => {}
        }
    }
    result
}

/// How two texts differ, without their content: the difference of lengths and the class of the
/// characters where they first part, a letter or a digit as such and anything else by its code.
fn text_shape(ours: &str, theirs: &str) -> String {
    let class = |character: Option<char>| match character {
        None => "end".to_owned(),
        Some(c) if c.is_ascii_digit() => "digit".to_owned(),
        Some(c) if c.is_alphabetic() => "letter".to_owned(),
        Some(c) => format!("U+{:04X}", u32::from(c)),
    };
    let mut ours_chars = ours.chars();
    let mut theirs_chars = theirs.chars();
    let (first_ours, first_theirs) = loop {
        let (a, b) = (ours_chars.next(), theirs_chars.next());
        if a != b || a.is_none() {
            break (a, b);
        }
    };
    let longer = i64::try_from(ours.chars().count()).unwrap_or(0)
        - i64::try_from(theirs.chars().count()).unwrap_or(0);
    let before = ours
        .chars()
        .zip(theirs.chars())
        .take_while(|(a, b)| a == b)
        .last()
        .map(|(c, _)| c);
    format!(
        "after {} ours {} oracle {} (ours longer by {longer})",
        class(before),
        class(first_ours),
        class(first_theirs)
    )
}

impl Tally {
    fn add_difference(
        &mut self,
        workbook: &Workbook,
        at: (usize, CellPos),
        ours: Option<&Value>,
        theirs: (&str, &str),
    ) {
        let (sheet, pos) = at;
        let (kind, value) = theirs;
        let oracle_kind = match kind {
            "n" => "number",
            "s" => "text",
            _ => "error",
        };
        let ours_kind = kind_of(ours);
        *self
            .kinds
            .entry(format!("ours {ours_kind}, oracle {oracle_kind}"))
            .or_default() += 1;
        *self
            .by_function
            .entry(category(workbook, sheet, pos))
            .or_default() += 1;
        if let Some(Value::Error(found)) = ours {
            let theirs_text = if kind == "e" { value } else { oracle_kind };
            *self
                .errors
                .entry(format!("{} (oracle {theirs_text})", found.as_text()))
                .or_default() += 1;
        }
        if let (Some(Value::Text(found)), "s") = (ours, kind) {
            *self
                .text_shapes
                .entry(format!(
                    "{} in {}",
                    text_shape(found, value),
                    expression_at(workbook, sheet, pos).map_or_else(String::new, |e| skeleton(&e))
                ))
                .or_default() += 1;
        }
        if let (Some(Value::Number(n)), "n", Ok(expected)) = (ours, kind, value.parse::<f64>()) {
            let relative = ((n - expected) / expected.abs().max(f64::MIN_POSITIVE)).abs();
            let bucket = if relative < 1e-13 {
                "under 1e-13"
            } else if relative < 1e-9 {
                "under 1e-9"
            } else if relative < 1e-3 {
                "under 1e-3"
            } else {
                "more"
            };
            *self.digits.entry(bucket).or_default() += 1;
            if bucket == "more"
                && let Some(expression) = expression_at(workbook, sheet, pos)
            {
                let ratio = if expected == 0.0 {
                    f64::NAN
                } else {
                    n / expected
                };
                *self
                    .big_numbers
                    .entry(format!("{} ratio {ratio:.3}", skeleton(&expression)))
                    .or_default() += 1;
            }
        }
    }

    fn print(&self) {
        println!(
            "compared {}, equal {}, different {}",
            self.compared,
            self.equal,
            self.compared - self.equal
        );
        println!("  equal within the tolerance: {}", self.tolerated);
        for (kind, count) in &self.kinds {
            println!("  {kind}: {count}");
        }
        for (bucket, count) in &self.digits {
            println!("  numbers that differ by {bucket}: {count}");
        }
        for (error, count) in &self.errors {
            println!("  our error {error}: {count}");
        }
        let mut shapes: Vec<(&String, &usize)> = self.roots.iter().collect();
        shapes.sort_by(|a, b| b.1.cmp(a.1));
        println!(
            "  formulas that differ without reading a cell that differs: {}",
            self.roots.values().sum::<usize>()
        );
        for (shape, count) in shapes.into_iter().take(12) {
            println!(
                "    {count}: {}",
                shape.chars().take(150).collect::<String>()
            );
        }
        for (shape, count) in self.big_numbers.iter().take(10) {
            println!(
                "  number that differs: {count} x {}",
                shape.chars().take(170).collect::<String>()
            );
        }
        let mut texts: Vec<(&String, &usize)> = self.text_shapes.iter().collect();
        texts.sort_by(|a, b| b.1.cmp(a.1));
        for (shape, count) in texts.into_iter().take(10) {
            println!(
                "  text that differs: {count} x {}",
                shape.chars().take(230).collect::<String>()
            );
        }
        let mut shapes: Vec<(&String, &usize)> = self.shapes.iter().collect();
        shapes.sort_by(|a, b| b.1.cmp(a.1));
        for (shape, count) in shapes.into_iter().take(12) {
            println!(
                "  differs: {count} x {}",
                shape.chars().take(230).collect::<String>()
            );
        }
        let mut functions: Vec<(&String, &usize)> = self.by_function.iter().collect();
        functions.sort_by(|a, b| b.1.cmp(a.1));
        for (function, count) in functions.into_iter().take(10) {
            println!("  first function {function}: {count}");
        }
    }
}

/// The clock of the calculation: the time of the system in the zone that the environment variable
/// `UTC_OFFSET_MINUTES` gives (UTC when it is absent), which is the one the oracle uses for its own
/// clock.
fn clock() -> Result<Clock, Box<dyn std::error::Error>> {
    let utc_offset_minutes =
        std::env::var("UTC_OFFSET_MINUTES").map_or(Ok(0), |text| text.parse())?;
    Ok(Clock::System { utc_offset_minutes })
}

/// The kinds of the oracle and the places that differ.
type Compared = (OracleKinds, Vec<(usize, CellPos)>);

/// The most rows and columns after the first of a range that the summary of its cells counts.
const SUMMARY_ROWS: u32 = 400;
const SUMMARY_COLUMNS: u32 = 40;

type OracleKinds = std::collections::HashMap<(usize, u32, u32), String>;

/// What the single cells that a formula reads are, in ours and in the oracle: the value, whether
/// it is a formula, and the kind the oracle gives.
fn reads_of(
    workbook: &Workbook,
    expression: &Expr,
    at: (usize, &[&str]),
    oracle: &OracleKinds,
) -> String {
    let (sheet, sheets) = at;
    let areas = sheetrs_formula::precedents(expression, sheets, sheet, &[]);
    let mut summary: std::collections::BTreeMap<String, usize> = std::collections::BTreeMap::new();
    for area in areas
        .iter()
        .filter(|a| a.rows.0 != a.rows.1 || a.columns.0 != a.columns.1)
    {
        for row in area.rows.0..=area.rows.1.min(area.rows.0 + SUMMARY_ROWS) {
            for col in area.columns.0..=area.columns.1.min(area.columns.0 + SUMMARY_COLUMNS) {
                let cell = CellPos { row, col };
                let value = our_value(workbook, area.sheets.0, cell);
                let origin = if expression_at(workbook, area.sheets.0, cell).is_some() {
                    "formula"
                } else {
                    "constant"
                };
                let theirs = oracle
                    .get(&(area.sheets.0, row, col))
                    .map_or("none", |kept| kept.split(' ').next().unwrap_or("none"));
                *summary
                    .entry(format!(
                        "{} {origin} oracle {theirs}",
                        kind_of(value.as_ref())
                    ))
                    .or_default() += 1;
            }
        }
    }
    let range_summary = format!("{summary:?}");
    let reads: Vec<String> = areas
        .iter()
        .filter(|area| area.rows.0 == area.rows.1 && area.columns.0 == area.columns.1)
        .take(3)
        .map(|area| {
            let cell = CellPos {
                row: area.rows.0,
                col: area.columns.0,
            };
            let origin = if expression_at(workbook, area.sheets.0, cell).is_some() {
                "formula"
            } else {
                "constant"
            };
            let value = our_value(workbook, area.sheets.0, cell);
            let detail = match &value {
                Some(Value::Error(found)) => found.as_text().to_owned(),
                other => kind_of(other.as_ref()).to_owned(),
            };
            let theirs = oracle
                .get(&(area.sheets.0, cell.row, cell.col))
                .map_or("none", |kept| kept.split(' ').next().unwrap_or("none"));
            format!("{detail} {origin} oracle {theirs}")
        })
        .collect();
    format!("{} ranges {range_summary}", reads.join(", "))
        .trim_start()
        .to_owned()
}

/// Compares each value of the oracle with ours, and returns the oracle kinds and the places that
/// differ.
fn compare_values(
    workbook: &Workbook,
    values: &str,
    tally: &mut Tally,
    different: &mut Different,
) -> Result<Compared, Box<dyn std::error::Error>> {
    let mut oracle = OracleKinds::new();
    let mut places = Vec::new();
    for line in fs::read_to_string(values)?.lines() {
        let parts: Vec<&str> = line.splitn(5, '\t').collect();
        let [sheet, row, column, kind, escaped] = parts.as_slice() else {
            continue;
        };
        let unescaped = unescape(escaped);
        let value = unescaped.as_str();
        let sheet: usize = sheet.parse()?;
        let pos = CellPos {
            row: row.parse()?,
            col: column.parse()?,
        };
        let kept = match *kind {
            "e" => value.to_owned(),
            "n" => format!("n {value}"),
            other => other.to_owned(),
        };
        oracle.insert((sheet, pos.row, pos.col), kept);
        tally.compared += 1;
        let ours = our_value(workbook, sheet, pos);
        if same_value(ours.as_ref(), kind, value) {
            tally.equal += 1;
        } else if within_tolerance(ours.as_ref(), kind, value) {
            tally.equal += 1;
            tally.tolerated += 1;
        } else {
            tally.add_difference(workbook, (sheet, pos), ours.as_ref(), (kind, value));
            different.add(sheet, pos);
            places.push((sheet, pos));
        }
    }
    Ok((oracle, places))
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut arguments = std::env::args().skip(1);
    let (Some(path), Some(values)) = (arguments.next(), arguments.next()) else {
        return Err("usage: compare <workbook> <values>".into());
    };
    let mut workbook = if std::path::Path::new(&path)
        .extension()
        .is_some_and(|extension| extension.eq_ignore_ascii_case("ods"))
    {
        sheetrs_ods::read(File::open(path)?)?
    } else {
        sheetrs_xlsx::read(File::open(path)?)?
    };
    let report = recalculate(
        &mut workbook,
        Options {
            now: clock()?,
            all: std::env::var("ALL").is_ok(),
        },
    )?;
    println!(
        "formulas {}, calculated {}, circular {}, unread {}",
        report.formulas, report.calculated, report.circular, report.unread
    );
    let sheet_names: Vec<String> = workbook.sheets().map(|v| v.name().to_owned()).collect();
    let sheets: Vec<&str> = sheet_names.iter().map(String::as_str).collect();
    let mut tally = Tally::default();
    let mut different = Different::default();
    let (oracle, places) = compare_values(&workbook, &values, &mut tally, &mut different)?;
    different.sort();
    let mut root_places: Vec<String> = Vec::new();
    for (sheet, pos) in places {
        let Some(expression) = expression_at(&workbook, sheet, pos) else {
            continue;
        };
        let reads = reads_of(&workbook, &expression, (sheet, &sheets), &oracle);
        let ratio = match (
            our_value(&workbook, sheet, pos),
            oracle.get(&(sheet, pos.row, pos.col)),
        ) {
            (Some(Value::Number(n)), Some(kept)) if kept.starts_with("n ") => {
                kept[2..].parse::<f64>().map_or(String::new(), |expected| {
                    if n.fract() == 0.0 && expected.fract() == 0.0 && n.abs() < 100.0 {
                        format!(" ours {n} oracle {expected}")
                    } else {
                        format!(" relative {:.1e}", (n - expected) / expected)
                    }
                })
            }
            _ => String::new(),
        };
        *tally
            .shapes
            .entry(format!("{} reads {reads}", skeleton(&expression)))
            .or_default() += 1;
        if reads_a_different_cell(&workbook, (sheet, pos), &sheets, &different) == Some(false) {
            *tally
                .roots
                .entry(format!("{} reads {reads}{ratio}", skeleton(&expression)))
                .or_default() += 1;
            root_places.push(format!("{sheet}\t{}\t{}\n", pos.row, pos.col));
        }
    }
    // `ROOTS_OUT` names a file for the place of each formula that gives the first error.
    if let Ok(path) = std::env::var("ROOTS_OUT") {
        fs::write(path, root_places.concat())?;
    }
    tally.print();
    Ok(())
}
