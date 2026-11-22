//! The numeric tolerance against the oracle: a number is the observed one to the bit, except
//! in the result of a function that `docs/numeric-exceptions.md` approves, where it may be as many
//! units of the last place away as that function's row of `numeric_tolerances.tsv` says, and in an
//! input with an open defect, where it may be as many as the cap of that input.

use std::sync::OnceLock;

/// One exception: a function, the most units of the last place its result may differ, and the
/// input that shows that difference. A row that is `open` is a defect that nobody approved, a cap on
/// that input alone; the others are approved for every call of the function.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Row {
    pub function: String,
    pub ulps: u64,
    pub case: String,
    pub open: bool,
}

const TABLE: &str = include_str!("../data/numeric_tolerances.tsv");

/// The approved exceptions, in the order of the file.
///
/// # Panics
///
/// When a row of the file is not `function`, `ulps` and `case` separated by tabs.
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
                    open: fields.next() == Some("open"),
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

/// Whether the text of a formula calls the function `name`.
fn calls(input: &str, name: &str) -> bool {
    if name == "^" {
        return input.contains('^');
    }
    let input = input.replace("_xlfn.", "");
    let call = format!("{name}(");
    input.match_indices(&call).any(|(at, _)| {
        input[..at]
            .chars()
            .next_back()
            .is_none_or(|before| !(before.is_ascii_alphanumeric() || matches!(before, '.' | '_')))
    })
}

/// The units of the last place that the result of `input` may differ: the cap of an open defect
/// when the table has one for the input, else the largest tolerance of the functions in the table
/// that the formula calls, and 0 when it calls none.
#[must_use]
pub fn allowed(input: &str) -> u64 {
    if let Some(row) = rows().iter().find(|row| row.open && row.case == input) {
        return row.ulps;
    }
    rows()
        .iter()
        .filter(|row| !row.open && calls(input, &row.function))
        .map(|row| row.ulps)
        .max()
        .unwrap_or(0)
}

/// The rows whose case is `input`.
pub fn rows_of_case(input: &str) -> impl Iterator<Item = &'static Row> {
    rows().iter().filter(move |row| row.case == input)
}
