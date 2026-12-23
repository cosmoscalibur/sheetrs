//! The numeric tolerance against the oracle: a number is the observed one to the bit, except
//! in the result of a function that `docs/numeric-exceptions.md` approves, where it may be as many
//! units of the last place away as that function's row of `numeric_tolerances.tsv` says, and in an
//! input with a recorded exception or an open defect, where it may be as many as the cap of that
//! input.

use std::sync::OnceLock;

use sheetrs_formula::ast::{Binary, Expr, Function, Kind};
use sheetrs_formula::{Context, Dialect, parse};

/// The most units of the last place that a recorded exception may have.
pub const EXCEPTION_LIMIT: u64 = 25;

/// What a row of the table says about its difference.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Standing {
    /// Approved for every call of the function.
    Approved,
    /// Approved for one input, from 2 units up to under [`EXCEPTION_LIMIT`]: a cap on that input alone.
    Exception,
    /// Approved for one input, at one unit: the difference is the library of mathematics and the
    /// function has other inputs that differ for another cause, so no tolerance of the function can
    /// be approved.
    Case,
    /// A defect that nobody approved, a cap on one input alone.
    Open,
}

/// One row: a function, the most units of the last place its result may differ, and the input that
/// shows that difference.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Row {
    pub function: String,
    pub ulps: u64,
    pub case: String,
    pub kind: Standing,
}

const TABLE: &str = include_str!("../data/numeric_tolerances.tsv");

/// The approved exceptions, in the order of the file.
///
/// # Panics
///
/// When a row of the file is not `function`, `ulps`, `case` and an optional kind separated by tabs.
#[must_use]
pub fn rows() -> &'static [Row] {
    static ROWS: OnceLock<Vec<Row>> = OnceLock::new();
    ROWS.get_or_init(|| {
        TABLE
            .lines()
            .filter(|line| !line.trim().is_empty())
            .map(|line| {
                let mut fields = line.split('\t');
                let (Some(function), Some(ulps), Some(case)) =
                    (fields.next(), fields.next(), fields.next())
                else {
                    panic!("numeric_tolerances.tsv: {line:?} is not function, ulps and case");
                };
                Row {
                    function: function.to_owned(),
                    ulps: ulps.parse().expect("numeric_tolerances.tsv: ulps"),
                    case: case.to_owned(),
                    kind: match fields.next() {
                        None | Some("") => Standing::Approved,
                        Some("exception") => Standing::Exception,
                        Some("case") => Standing::Case,
                        Some("open") => Standing::Open,
                        Some(other) => panic!("numeric_tolerances.tsv: {other:?} is not a kind"),
                    },
                }
            })
            .collect()
    })
}

/// The distance between two numbers in units of the last place, which is 0 for the same number
/// and for two zeros of any sign; `None` when they are not comparable (opposite signs that are not
/// zeros, or a `NaN`).
#[must_use]
pub fn ulps(a: f64, b: f64) -> Option<u64> {
    if a.is_nan() || b.is_nan() {
        return None;
    }
    if a.to_bits() == b.to_bits() || (a.abs().to_bits() == 0 && b.abs().to_bits() == 0) {
        return Some(0);
    }
    if a.is_sign_negative() != b.is_sign_negative() {
        return None;
    }
    Some(a.to_bits().abs_diff(b.to_bits()))
}

/// The name the parser gives a function: it reads `ORG.LIBREOFFICE.FOURIER` as `FOURIER`.
fn parsed_name(function: &str) -> &str {
    function
        .strip_prefix("ORG.LIBREOFFICE.")
        .unwrap_or(function)
}

/// The units of the last place that `function` is approved for, if the table has a row of it.
fn approved(function: &str) -> Option<u64> {
    rows()
        .iter()
        .filter(|row| {
            row.kind == Standing::Approved
                && parsed_name(&row.function).eq_ignore_ascii_case(function)
        })
        .map(|row| row.ulps)
        .max()
}

/// Whether `expression` is data or exact arithmetic over data: no call and no power, so the
/// inputs of the function that wraps it are the same numbers in both engines.
fn plain(expression: &Expr) -> bool {
    match &expression.kind {
        Kind::Number(_)
        | Kind::Text(_)
        | Kind::Boolean(_)
        | Kind::Error(_)
        | Kind::Reference(_)
        | Kind::ReferenceError(_)
        | Kind::TableReference { .. }
        | Kind::Name { .. }
        | Kind::Missing => true,
        Kind::Unary(_, inner) | Kind::Percent(inner, _) | Kind::Group(inner, _) => plain(inner),
        Kind::Chain { first, links } => {
            plain(first)
                && links
                    .iter()
                    .all(|link| link.operator != Binary::Power && plain(&link.operand))
        }
        Kind::Array(rows, _) => rows.iter().flatten().all(|(item, _)| plain(item)),
        Kind::Call { .. } => false,
    }
}

/// The units that the result of `expression` may differ: those of the approved function that is
/// the root of the formula (through parentheses, a sign and the `INDEX` that picks one item of its
/// result), and 0 for anything else, including a formula that merely calls one inside a longer
/// expression or an argument that is itself a call.
fn tolerance_of(expression: &Expr) -> u64 {
    match &expression.kind {
        Kind::Group(inner, _) | Kind::Unary(_, inner) => tolerance_of(inner),
        Kind::Chain { first, links }
            if matches!(links.as_slice(), [link]
                if link.operator == Binary::Power && plain(first) && plain(&link.operand)) =>
        {
            approved("^").unwrap_or(0)
        }
        Kind::Call {
            function: Function::Known(name),
            arguments,
            ..
        } if name.eq_ignore_ascii_case("INDEX") => match arguments.split_first() {
            Some((first, rest)) if rest.iter().all(|argument| plain(&argument.value)) => {
                tolerance_of(&first.value)
            }
            _ => 0,
        },
        Kind::Call {
            function: Function::Known(name),
            arguments,
            ..
        } if arguments.iter().all(|argument| plain(&argument.value)) => approved(name).unwrap_or(0),
        _ => 0,
    }
}

/// The units of the last place that the result of `input` may differ: the cap of an exception or
/// an open defect when the table has one for the input, else the tolerance of the approved function
/// that the formula is (read with the parser of the engine, so text that only looks like a call or
/// an operator does not count), and 0 for every other formula.
#[must_use]
pub fn allowed(input: &str) -> u64 {
    if let Some(row) = rows()
        .iter()
        .find(|row| row.kind != Standing::Approved && row.case == input)
    {
        return row.ulps;
    }
    parse(
        input,
        Dialect::Ooxml,
        Context {
            names: &[],
            sheets: None,
        },
    )
    .map_or(0, |expression| tolerance_of(&expression))
}

/// The rows whose case is `input`.
pub fn rows_of_case(input: &str) -> impl Iterator<Item = &'static Row> {
    rows().iter().filter(move |row| row.case == input)
}
