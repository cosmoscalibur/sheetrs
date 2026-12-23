//! Sums and comparisons give the bits and the errors that the oracle gives where numbers almost
//! cancel and where an argument is an error.

use std::collections::BTreeMap;
use std::path::Path;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};
use sheetrs_testkit::case::{Case, CellInput, Op, Read, SheetSpec};
use sheetrs_testkit::oracle;
use sheetrs_testkit::stale::{model_cell, oracle_cell};
use sheetrs_testkit::tolerance;

type TestResult = Result<(), Box<dyn std::error::Error>>;

/// The formulas go in column `K`, from the first row.
const FORMULA_COLUMN: u32 = 10;

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");

/// The calls that differ from the oracle, from the files `<set>_open_defects_*.tsv` (one for each cause).
fn open_calls(set: &str) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    sheetrs_testkit::defects::rows(Path::new(DATA), set)
}

/// The calls of `open_calls` with the units of the last place by which each differs, one row each: the call, a
/// tab and the units.
fn open_calls_with_units(set: &str) -> Result<Vec<(String, u64)>, Box<dyn std::error::Error>> {
    open_calls(set)?
        .into_iter()
        .map(|row| {
            let (call, units) = row.split_once('\t').ok_or("a call and its units")?;
            Ok((call.to_owned(), units.parse()?))
        })
        .collect()
}

/// A cell with data: a number, or a formula in a grammar that XLSX and the oracle share.
#[derive(Clone, Debug)]
enum Data {
    Number(f64),
    Text(&'static str),
    Formula(&'static str),
}

/// A formula in the grammar of the oracle (`;` between arguments) and in the grammar of XLSX.
fn call(name: &str, arguments: &[String]) -> (String, String) {
    (
        format!("={name}({})", arguments.join(";")),
        format!("{name}({})", arguments.join(",")),
    )
}

/// A formula of XLSX in the grammar of the oracle: `;` between arguments, and `;` and `|` between the
/// columns and the rows of an array. What is quoted stays as it is.
fn to_oracle(text: &str) -> String {
    // The oracle writes `SKEW.P` as `SKEWP`.
    let text = text
        .replace("_xlfn.SKEW.P", "SKEWP")
        .replace("_xlfn.", "")
        .replace("_xlws.", "");
    let (mut out, mut quoted, mut array) = (String::new(), false, false);
    for character in text.chars() {
        out.push(match character {
            '"' => {
                quoted = !quoted;
                '"'
            }
            '{' if !quoted => {
                array = true;
                '{'
            }
            '}' if !quoted => {
                array = false;
                '}'
            }
            ',' if !quoted => ';',
            ';' if !quoted && array => '|',
            other => other,
        });
    }
    out
}

fn letters(column: usize) -> String {
    sheetrs_testkit::stale::column_letters(u32::try_from(column).unwrap_or(0))
}

/// Compares the engine with the oracle on `formulas` over `data`, and lists the differences.
fn differences(
    data: &BTreeMap<String, Data>,
    formulas: &[(String, String)],
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let mut cells: BTreeMap<String, CellInput> = BTreeMap::new();
    for (at, content) in data {
        cells.insert(
            at.clone(),
            match content {
                Data::Number(number) => CellInput::Number(*number),
                Data::Text(text) => CellInput::Text((*text).to_owned()),
                Data::Formula(text) => CellInput::Text(format!("={}", to_oracle(text))),
            },
        );
    }
    for (row, (oracle_text, _)) in formulas.iter().enumerate() {
        cells.insert(
            format!("K{}", row + 1),
            CellInput::Text(oracle_text.clone()),
        );
    }
    let case = Case {
        name: "sums".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells,
        }],
        ops: vec![Op::RecalculateHard],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: format!("K1:K{}", formulas.len()),
        }],
    };
    let observed = oracle::run(&[case])?.into_observed()?;
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    let position = |at: &str| -> Result<CellPos, Box<dyn std::error::Error>> {
        let split = at.find(|c: char| c.is_ascii_digit()).ok_or("address")?;
        let column = at[..split]
            .bytes()
            .fold(0_u32, |n, b| n * 26 + u32::from(b - b'A' + 1))
            - 1;
        Ok(CellPos {
            row: at[split..].parse::<u32>()? - 1,
            col: column,
        })
    };
    for (at, content) in data {
        let cell = match content {
            Data::Number(number) => Cell {
                value: Value::Number(*number),
                formula: None,
                stale: false,
            },
            Data::Text(text) => Cell {
                value: Value::Text((*text).into()),
                formula: None,
                stale: false,
            },
            Data::Formula(text) => Cell {
                value: Value::Number(0.0),
                formula: Some(Formula::Text((*text).to_owned())),
                stale: true,
            },
        };
        sheet.set(position(at)?, &cell)?;
    }
    for (row, (_, text)) in formulas.iter().enumerate() {
        sheet.set(
            CellPos {
                row: u32::try_from(row)?,
                col: FORMULA_COLUMN,
            },
            &Cell {
                value: Value::Number(0.0),
                formula: Some(Formula::Text(text.clone())),
                stale: true,
            },
        )?;
    }
    sheet.finish();
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(45_000.0),
            all: true,
        },
    )?;
    let mut found = Vec::new();
    for (row, line) in observed[0].reads[0].cells.iter().enumerate() {
        let pos = CellPos {
            row: u32::try_from(row)?,
            col: FORMULA_COLUMN,
        };
        let (ours, theirs) = (model_cell(&workbook, "S1", pos), oracle_cell(&line[0]));
        if ours != theirs {
            found.push(format!(
                "{}: oracle {theirs}, model {ours}",
                formulas[row].1
            ));
        }
    }
    Ok(found)
}

fn assert_none(found: &[String]) {
    assert!(
        found.is_empty(),
        "{} differ\n{}",
        found.len(),
        found.join("\n")
    );
}

/// A big number and its opposite among numbers that a plain sum loses: only the last number added
/// cancels what the others add up to, in a column, a row and the arguments of a call.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_sum_cancels_only_with_the_last_number_added_as_the_oracle_does() -> TestResult {
    let mut data = BTreeMap::new();
    let mut formulas = Vec::new();
    for count in [5_usize, 17] {
        for cancel in 1..count {
            let slot = formulas.len();
            for position in 0..count {
                let value = match position {
                    0 => 1e16,
                    at if at == cancel => -1e16,
                    _ => 1.0,
                };
                data.insert(
                    format!("{}{}", letters(11 + slot), position + 1),
                    Data::Number(value),
                );
                data.insert(
                    format!("{}{}", letters(position), 100 + slot),
                    Data::Number(value),
                );
            }
            let column = letters(11 + slot);
            formulas.push(call("SUM", &[format!("{column}1:{column}{count}")]));
            let last = letters(count - 1);
            formulas.push(call(
                "SUM",
                &[format!("A{}:{last}{}", 100 + slot, 100 + slot)],
            ));
        }
    }
    for scale in ["1E15", "1E16", "1E10"] {
        for small in ["0.5", "1", "3", "0.1", "1E-10"] {
            for order in [
                [0, 1, 2],
                [0, 2, 1],
                [1, 0, 2],
                [1, 2, 0],
                [2, 0, 1],
                [2, 1, 0],
            ] {
                let terms = [scale.to_owned(), small.to_owned(), format!("-{scale}")];
                let arguments: Vec<String> = order.iter().map(|at| terms[*at].clone()).collect();
                formulas.push(call("SUM", &arguments));
            }
        }
    }
    assert_none(&differences(&data, &formulas)?);
    Ok(())
}

/// Two numbers that differ by a few units of the last place are equal for an addition, a subtraction
/// and a comparison under a relative `2^-48` and under half a unit of the 15th digit, and whole numbers
/// are never equal.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn numbers_a_few_units_apart_are_equal_for_addition_subtraction_and_comparison() -> TestResult {
    let mut data = BTreeMap::new();
    let mut formulas = Vec::new();
    let bases = [
        1.0_f64, 1.5, 3.0, 10.0, 100.0, 0.1, 1e15, 3e15, 1e-5, 12345.678,
    ];
    let mut row = 1;
    for base in bases {
        let unit = ulp(base);
        for steps in (1..=40).chain([64]) {
            let other = base + f64::from(steps) * unit;
            data.insert(format!("A{row}"), Data::Number(base));
            data.insert(format!("B{row}"), Data::Number(other));
            data.insert(format!("C{row}"), Data::Number(-other));
            for text in [
                format!("A{row}+C{row}"),
                format!("B{row}-A{row}"),
                format!("A{row}=B{row}"),
                format!("A{row}<B{row}"),
            ] {
                formulas.push((format!("={text}"), text));
            }
            row += 1;
        }
    }
    assert_none(&differences(&data, &formulas)?);
    Ok(())
}

/// The distance between a number and the next one that is bigger.
fn ulp(number: f64) -> f64 {
    f64::from_bits(number.to_bits() + 1) - number
}

/// An error among the cells of the arguments: the oracle looks at the last argument first, takes the
/// first column of a reference that has an error, and `SUM` gives the last error of that column
/// where the others give the first.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_error_of_a_sum_over_cells_with_errors_is_the_one_of_the_oracle() -> TestResult {
    let mut data = BTreeMap::new();
    for (at, content) in [
        ("A1", Data::Formula("NA()")),
        ("A2", Data::Number(1.0)),
        ("A3", Data::Formula("1/0")),
        ("A4", Data::Number(2.0)),
        ("B1", Data::Formula("SQRT(-1)")),
        ("B2", Data::Number(3.0)),
        ("B3", Data::Formula("VALUE(\"x\")")),
        ("B4", Data::Number(4.0)),
        ("C1", Data::Number(1.0)),
        ("C2", Data::Number(2.0)),
    ] {
        data.insert(at.to_owned(), content);
    }
    let mut formulas = Vec::new();
    let references = [
        "A1:A4", "A1:A3", "A1:A2", "A2:A4", "A1:B4", "A1:B2", "A3:B4", "B1:B4", "C1:C2", "A1",
        "A3", "B1", "B3",
    ];
    for name in ["SUM", "AVERAGE", "MAX", "MIN"] {
        for first in references {
            formulas.push(call(name, &[first.to_owned()]));
            for second in references {
                formulas.push(call(name, &[first.to_owned(), second.to_owned()]));
            }
        }
    }
    assert_none(&differences(&data, &formulas)?);
    Ok(())
}

/// A number that is not whole and reaches `1E15` is written with an exponent when it is joined to a
/// text, and a whole one is written in full up to `2^53`.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn big_numbers_joined_to_a_text_are_written_as_the_oracle_writes_them() -> TestResult {
    let mut data = BTreeMap::new();
    let mut formulas = Vec::new();
    let values = [
        1_000_000_000_000_000.1,
        3_000_000_000_000_000.5,
        123_456_789_012_345.6,
        1_234_567_890_123_456.5,
        1e15,
        99_999_999_999_999.99,
        9_007_199_254_740_993.0,
        1_234_567_890_123_456.0,
    ];
    for (row, value) in values.into_iter().enumerate() {
        data.insert(format!("A{}", row + 1), Data::Number(value));
        let text = format!("A{}&\"\"", row + 1);
        formulas.push((format!("={text}"), text));
    }
    assert_none(&differences(&data, &formulas)?);
    Ok(())
}

/// A cell that holds a text, a number written as a text, an error or nothing, read by the operators and
/// by functions of every family, gives what the oracle gives.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn operators_and_functions_over_cells_of_every_type_match_the_oracle() -> TestResult {
    let mut data = BTreeMap::new();
    let cells = [
        Data::Text("abc"),
        Data::Text("12"),
        Data::Formula("NA()"),
        Data::Number(5.0),
        Data::Text("1e3"),
        Data::Text("TRUE"),
        Data::Text(" 7 "),
        Data::Text("1,5"),
        Data::Text("50%"),
        Data::Text("2020-01-05"),
        Data::Text("0x10"),
        Data::Formula("1/0"),
        Data::Formula("VALUE(\"x\")"),
    ];
    for (row, content) in cells.into_iter().enumerate() {
        data.insert(format!("A{}", row + 1), content);
    }
    let mut formulas = Vec::new();
    for row in 1..=14 {
        let cell = format!("A{row}");
        for template in [
            "{}+1",
            "SUM({})",
            "IF({},1,2)",
            "{}&\"x\"",
            "ISNUMBER({})",
            "COUNT({})",
            "ISERROR({})",
            "{}=0",
            "{}=\"\"",
            "{}*2",
            "AVERAGE({})",
            "MAX({})",
            "ISTEXT({})",
            "ISBLANK({})",
            "LEN({})",
            "VALUE({})",
            "N({})",
            "ABS({})",
            "AND({},TRUE)",
            "NOT({})",
            "-{}",
            "{}>1",
            "COUNTA({})",
        ] {
            let text = template.replace("{}", &cell);
            formulas.push((format!("={}", to_oracle(&text)), text));
        }
    }
    assert_none(&differences(&data, &formulas)?);
    Ok(())
}

/// A text read as a number: the spaces that surround it, the negative forms of accounting, times
/// whose minutes and seconds go past 59, and dates before 1582-10-15, which are of the Julian calendar.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn texts_read_as_numbers_match_the_oracle() -> TestResult {
    let mut texts: Vec<String> = Vec::new();
    for time in [
        "10:60",
        "10:999",
        "10:30:60",
        "10:30:999",
        "10:60:60",
        "10:30.5",
        "10:61 PM",
        "10000:00",
        "25:00",
        "13:00 PM",
        "-1:00",
    ] {
        texts.push(format!("TIMEVALUE(\"{time}\")"));
    }
    for number in [
        "(1)",
        "(1.5)",
        "(1,000)",
        "( 1 )",
        "(1)%",
        "5-",
        "5.5-",
        "1,000-",
        "$(5)",
        "($5)",
        "(1e3)",
        "5e3-",
        "(12:30)",
        "5 -",
        "5--",
        "-5-",
        "((1))",
        "(-1)",
        "(50%)",
        "(1/2/2020)",
        "()",
    ] {
        texts.push(format!("VALUE(\"{number}\")"));
    }
    for code in [9, 10, 13, 32, 133, 160, 5760, 8192, 8199, 8203, 8239, 12288] {
        texts.push(format!("VALUE(_xlfn.UNICHAR({code})&\"5\")"));
        texts.push(format!("VALUE(\"5\"&_xlfn.UNICHAR({code}))"));
    }
    for date in [
        "1500-06-15",
        "1582-10-04",
        "1582-10-05",
        "1582-10-14",
        "1582-10-15",
        "1000-01-01",
        "0100-02-29",
        "1500-02-29",
        "1700-02-29",
        "0001-01-01",
        "0004-02-29",
    ] {
        texts.push(format!("DATEVALUE(\"{date}\")"));
    }
    let formulas: Vec<(String, String)> = texts
        .into_iter()
        .map(|text| (format!("={}", to_oracle(&text)), text))
        .collect();
    assert_none(&differences(&BTreeMap::new(), &formulas)?);
    Ok(())
}

/// The calls of `texts` over `A1` holding 1, `B1` a text and `B2` holding 1 give what the oracle gives.
fn match_the_oracle_over_a_text_and_numbers(texts: &[&str]) -> TestResult {
    let mut data = BTreeMap::new();
    data.insert("A1".to_owned(), Data::Number(1.0));
    data.insert("B1".to_owned(), Data::Text("a"));
    data.insert("B2".to_owned(), Data::Number(1.0));
    let formulas: Vec<(String, String)> = texts
        .iter()
        .map(|text| (format!("={}", to_oracle(text)), (*text).to_owned()))
        .collect();
    assert_none(&differences(&data, &formulas)?);
    Ok(())
}

/// The items of an array written in a formula are constants and its rows have the same length.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_items_of_an_array_written_in_a_formula_are_constants_as_in_the_oracle() -> TestResult {
    match_the_oracle_over_a_text_and_numbers(&[
        "SUM({1+1})",
        "SUM({A1})",
        "SUM({SUM(1)})",
        "SUM({\"a\"&\"b\"})",
        "SUM({--1})",
        "SUM({1%})",
        "SUM({(1)})",
        "SUM({2^2})",
        "SUM({-1})",
        "SUM({+1})",
        "SUM({1,2;3})",
        "SUM({1,2;3,4,5})",
        "SUM({TRUE,2})",
        "ROWS({1+1;2})",
        "SUM({#N/A})",
        "SUM({1,-2;3,4})",
        "SUM({{1}})",
        "SUM({1,{2}})",
        "SUM({1+{2}})",
        "SUM({-{1}})",
        "SUM({SUM({1})})",
    ])
}

/// A function that does not exist, called with arguments in what an error trap looks at, makes the
/// formula a missing operator.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_function_that_does_not_exist_in_what_an_error_trap_looks_at_is_as_in_the_oracle() -> TestResult
{
    match_the_oracle_over_a_text_and_numbers(&[
        "IFERROR(NOSUCH(1),3)",
        "IFERROR(1+NOSUCH(1),3)",
        "IFERROR(SUM(NOSUCH(1)),3)",
        "IF(ISERROR(NOSUCH(1)),3,4)",
        "ISERROR(NOSUCH(1))",
        "ISNA(NOSUCH(1))",
        "IFERROR(1/0,NOSUCH(1))",
        "IFERROR(1,NOSUCH(1))",
        "SUM(NOSUCH(1))",
        "IF(TRUE,NOSUCH(1),2)",
        "IFERROR(NOSUCH(),3)",
    ])
}

/// `AND` and `OR` refuse a text in an array written in the call, which `NOT` takes as true.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn and_or_and_not_take_the_text_of_an_array_as_the_oracle_does() -> TestResult {
    match_the_oracle_over_a_text_and_numbers(&[
        "AND({\"a\",1})",
        "AND({1,\"a\"})",
        "OR({\"a\",0})",
        "AND({\"1\",1})",
        "AND({\"\"})",
        "OR({\"x\"})",
        "NOT({\"a\"})",
        "NOT({\"a\";1})",
        "NOT({\"\"})",
        "NOT({\"1\"})",
        "NOT({\"0\"})",
        "AND(B1:B2)",
    ])
}

/// The statistics that fold their arguments, called with an array written in them.
fn folded_statistics() -> Vec<String> {
    let mut texts: Vec<String> = Vec::new();
    // The statistics that fold their arguments calculate an array written in them item by item.
    let years = "YEAR({44200,45200,46000,47000,48000})";
    for name in [
        "SUM",
        "AVERAGE",
        "MIN",
        "MAX",
        "COUNT",
        "MEDIAN",
        "STDEV",
        "VAR",
        "GEOMEAN",
        "HARMEAN",
        "AVERAGEA",
        "MINA",
        "MAXA",
        "_xlfn.VAR.S",
        "_xlfn.VAR.P",
        "_xlfn.STDEV.S",
        "_xlfn.STDEV.P",
        "VARA",
        "STDEVA",
        "VARPA",
        "STDEVPA",
        "DEVSQ",
        "AVEDEV",
        "KURT",
        "SKEW",
        "MODE",
        "_xlfn.SKEW.P",
        "_xlfn.MODE.SNGL",
        "STDEVP",
        "VARP",
        "SUMSQ",
        "PRODUCT",
        "COUNTA",
    ] {
        texts.push(format!("{name}({years})"));
    }
    for extra in [
        "PERCENTILE(%,0.5)",
        "QUARTILE(%,2)",
        "_xlfn.PERCENTILE.EXC(%,0.5)",
        "TRIMMEAN(%,0.2)",
        "PERCENTRANK(%,2021)",
        "LARGE(%,2)",
        "SMALL(%,2)",
        "CORREL(%,{1,2,3,4,5})",
        "SLOPE(%,{1,2,3,4,5})",
        "INTERCEPT(%,{1,2,3,4,5})",
        "RSQ(%,{1,2,3,4,5})",
        "_xlfn.PERCENTILE.INC(%,0.5)",
        "_xlfn.QUARTILE.INC(%,2)",
        "_xlfn.QUARTILE.EXC(%,2)",
        "_xlfn.PERCENTRANK.INC(%,2021)",
        "_xlfn.PERCENTRANK.EXC(%,2021)",
        "PEARSON(%,{1,2,3,4,5})",
        "COVAR(%,{1,2,3,4,5})",
        "_xlfn.COVARIANCE.P(%,{1,2,3,4,5})",
        "_xlfn.COVARIANCE.S(%,{1,2,3,4,5})",
        "STEYX(%,{2,1,4,3,5})",
        "SUBTOTAL(9,%)",
    ] {
        texts.push(extra.replace('%', years));
    }
    texts
}

/// Rounding of the numbers just under a powers of ten.
fn near_powers_of_ten() -> Vec<String> {
    let mut texts: Vec<String> = Vec::new();
    // Numbers just under a power of ten, where the exponent that the oracle takes from the logarithm
    // is the one of the power.
    for power in [1.0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8] {
        let mut value: f64 = power;
        for _ in 0..8 {
            value = value.next_down();
            for name in ["ROUND", "ROUNDUP"] {
                texts.push(format!("{name}({value:?},0)"));
                texts.push(format!("{name}({:?},2)", value / 100.0));
            }
        }
    }
    texts
}

/// The lines of `differences` that are not the open calls of `open` (the ones that start with them),
/// and a line for each open call that is calculated as the oracle, which leaves its list.
fn without_open(lines: &[String], open: &[String]) -> Vec<String> {
    let mut found: Vec<String> = lines
        .iter()
        .filter(|line| !open.iter().any(|call| line.starts_with(call.as_str())))
        .cloned()
        .collect();
    for call in open {
        if !lines.iter().any(|line| line.starts_with(call.as_str())) {
            found.push(format!(
                "{call} is listed as open and is calculated as the oracle"
            ));
        }
    }
    found
}

/// `ROUNDDOWN` and `TRUNC` of the 40 numbers under a whole number, one unit of the last place apart:
/// below `1E12` the oracle cuts them as rounded to 15 digits, and from `1E12` as they are. The calls
/// of `ROUNDDOWN_AND_TRUNC_JUST_UNDER_A_WHOLE_NUMBER` are the ones where the engine and the oracle differ.
fn under_whole_numbers() -> Vec<String> {
    let mut texts: Vec<String> = Vec::new();
    let mut add = |value: f64, places: i32| {
        texts.push(format!("ROUNDDOWN({value:?},{places})"));
        texts.push(format!("TRUNC({value:?},{places})"));
    };
    for whole in [
        1.0, 2.0, 7.0, 10.0, 99.0, 123.0, 1000.0, 4096.0, 1e5, 123_456.0, 1e8, 1e13, 5e13, 1e14,
    ] {
        let mut value: f64 = whole;
        for _ in 0..40 {
            value = value.next_down();
            add(value, 0);
        }
    }
    for whole in [1.0, 7.0, 123.0, 1e5] {
        let mut value: f64 = whole / 100.0;
        for _ in 0..40 {
            value = value.next_down();
            add(value, 2);
        }
    }
    texts
}

/// The calls of `texts` over `A1:A3` holding 1, 2 and 3 give what the oracle gives, but for the calls of
/// `open` (the ones that start with them), which still differ.
fn match_the_oracle(texts: &[&str], open: &[String]) -> TestResult {
    let mut data = BTreeMap::new();
    for (row, value) in [1.0, 2.0, 3.0].into_iter().enumerate() {
        data.insert(format!("A{}", row + 1), Data::Number(value));
    }
    let formulas: Vec<(String, String)> = texts
        .iter()
        .map(|text| (format!("={}", to_oracle(text)), (*text).to_owned()))
        .collect();
    assert_none(&without_open(&differences(&data, &formulas)?, open));
    Ok(())
}

/// [`match_the_oracle`] over calls that are built as a list of texts.
fn match_the_oracle_owned(texts: &[String], open: &[String]) -> TestResult {
    let texts: Vec<&str> = texts.iter().map(String::as_str).collect();
    match_the_oracle(&texts, open)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn rounding_of_whole_numbers_of_15_digits_or_more_matches_the_oracle() -> TestResult {
    match_the_oracle(
        &[
            "ROUND(2^53+2,-1)",
            "ROUNDUP(9007199254740994,-1)",
            "ROUNDDOWN(9007199254740994,-1)",
            "ROUND(1E15+4,-1)",
            "ROUND(1E16+4,-1)",
            "ROUND(5E15+5,-1)",
            "ROUND(1234567890123455,-1)",
            "ROUND(123456789012345.5,0)",
            "ROUND(2.675,2)",
            "ROUND(1.005,2)",
            "ROUNDUP(5,-308)",
        ],
        &[],
    )
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn mod_of_large_numbers_matches_the_oracle() -> TestResult {
    match_the_oracle(
        &[
            "MOD(2^53,3)",
            "MOD(1E20,7)",
            "MOD(1E15+1,2)",
            "MOD(1E17+4,3)",
            "MOD(1E22,10)",
        ],
        &[],
    )
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn an_approximate_lookup_skips_a_header_of_another_kind_as_the_oracle_does() -> TestResult {
    match_the_oracle(
        &[
            "MATCH(2,{\"h\",5,3,1},-1)",
            "MATCH(4,{\"h\",1,3,5},1)",
            "MATCH(4,{1,3,5,\"h\"},1)",
            "LOOKUP(2,{\"h\",1,3})",
            "LOOKUP(4,{\"h\",1,3,5})",
            "VLOOKUP(2,{\"h\",\"a\";1,\"b\";3,\"c\"},2,TRUE)",
        ],
        &[],
    )
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_code_pages_of_char_match_the_oracle() -> TestResult {
    match_the_oracle(
        &[
            "CODE(CHAR(128))",
            "CODE(CHAR(200))",
            "_xlfn.UNICODE(CHAR(255))",
            "LEN(CHAR(150))",
        ],
        &[],
    )
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn unique_tells_the_numbers_apart_as_the_oracle_does() -> TestResult {
    match_the_oracle(
        &[
            "ROWS(_xlfn.UNIQUE({0;FALSE;\"\";0}))",
            "ROWS(_xlfn.UNIQUE({1;1.0000000000000002;1.000000000000004;1.00000000000001}))",
            "ROWS(_xlfn.UNIQUE({\"a\";\"A\";\"a\"}))",
            "ROWS(_xlfn.UNIQUE(IF(A1:A3>1,A1:A3,\"\")))",
        ],
        &[],
    )
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn sums_that_cancel_give_the_bits_of_the_oracle() -> TestResult {
    match_the_oracle(
        &[
            "0.1+0.2-0.3",
            "1-0.9-0.1",
            "0.57*100-57",
            "4.35*100-435",
            "1.005*1000-1005",
            "3*0.1-0.3",
            "1E15+0.3-1E15",
            "0.1+0.2-0.3=0",
        ],
        &[],
    )
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_year_and_the_month_of_a_serial_far_before_the_year_one_match_the_oracle() -> TestResult {
    match_the_oracle(&["YEAR(-700000)", "MONTH(-700000)"], &[])
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn days_of_far_serials_are_read_as_the_oracle_reads_them() -> TestResult {
    match_the_oracle(
        &[
            "DAY(20000000)",
            "DAY(2146790053)",
            "DAY(2146790054)",
            "DAY(-20000000)",
            "DAYS360(0,11000000)",
            "DAYS360(0,20000000)",
            "DAYS360(0,20000000,1)",
            "DAYS360(20000000,30000000)",
            "DAYS360(0,-20000000)",
            "DAYS360(0,2146790052)",
            "DAYS360(0,2147483647)",
            "DAYS360(2147483647,1)",
            "DAYS360(-2147483648,2147483647)",
        ],
        &[],
    )
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_case_of_letters_with_their_own_mapping_matches_the_oracle() -> TestResult {
    match_the_oracle(
        &[
            "PROPER(\"ǆa ßa İa\")",
            "SEARCH(\"ǅ\",\"aǆb\")",
            "SEARCH(\"i\",\"aİb\")",
        ],
        &[],
    )
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn week_numbers_match_the_oracle() -> TestResult {
    let mut texts: Vec<String> = Vec::new();
    for date in [
        43830, 43831, 43832, 43833, 43834, 43835, 43836, 44196, 44197, 44198, 44199, 44200, 44201,
        44202, 44203, 44562, 44563, 44564, 44565, 44566, 44567, 44568, 45291, 45292, 45293, 45296,
    ] {
        for mode in [1, 2, 21] {
            texts.push(format!("WEEKNUM({date},{mode})"));
        }
        texts.push(format!("_xlfn.ISOWEEKNUM({date})"));
    }
    match_the_oracle_owned(&texts, &[])
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn gcd_and_lcm_match_the_oracle() -> TestResult {
    match_the_oracle(
        &[
            "GCD(12,18)",
            "GCD(0,0)",
            "GCD(1.9,3)",
            "GCD(-1,2)",
            "LCM(4,6)",
        ],
        &[],
    )
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_text_with_a_line_break_matches_the_oracle() -> TestResult {
    let nl = "\"a\"&CHAR(10)&\"b\"";
    let texts = [
        format!("LEN({nl})"),
        format!("EXACT({nl},{nl})"),
        format!("EXACT({nl},\"a b\")"),
        format!("{nl}={nl}"),
        format!("{nl}<>\"a b\""),
        format!("SUBSTITUTE({nl},CHAR(10),\"-\")"),
        format!("FIND(CHAR(10),{nl})"),
        format!("LEN(TRIM({nl}))"),
        format!("LEN(CLEAN({nl}))"),
        format!("CODE(MID({nl},2,1))"),
    ];
    match_the_oracle_owned(&texts, &[])
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_functions_that_fold_an_array_calculate_it_item_by_item_as_the_oracle_does() -> TestResult {
    match_the_oracle_owned(&folded_statistics(), &[])
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn rounding_just_under_a_power_of_ten_matches_the_oracle() -> TestResult {
    match_the_oracle_owned(&near_powers_of_ten(), &[])
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn rounddown_and_trunc_just_under_a_whole_number_match_the_oracle_but_for_the_open_defects()
-> TestResult {
    match_the_oracle_owned(&under_whole_numbers(), &open_calls("oracle_rounding")?)
}

/// Functions that take ranges (or give arrays) inside the functions that fold their arguments: the
/// array mode that a fold forces on an array written in its arguments does not reach what a nested
/// function takes as a range.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn ranges_nested_in_folding_functions_stay_ranges_as_in_the_oracle() -> TestResult {
    let mut data = BTreeMap::new();
    let values = [
        [1.0, 4.0, 0.0, 7.0, 8.0],
        [2.0, 5.0, 0.0, 9.0, 6.0],
        [3.0, 6.0, 0.0, 1.0, 2.0],
        [5.0, 2.0, 0.0, 3.0, 4.0],
        [4.0, 1.0, 0.0, 2.0, 9.0],
    ];
    for (row, line) in values.iter().enumerate() {
        for (column, value) in line.iter().enumerate() {
            data.insert(
                format!("{}{}", letters(column), row + 1),
                Data::Number(*value),
            );
        }
    }
    let nested = [
        "MMULT(A1:B2,D1:E2)",
        "TRANSPOSE(A1:A3)",
        "INDEX(A1:C3,2,0)",
        "IF(A1:A3>1,1,0)",
        "_xlfn._xlws.SORT(A1:A3)",
        "_xlfn.UNIQUE(A1:A3)",
        "FREQUENCY(A1:A3,{1,2})",
        "LINEST(A1:A5,B1:B5)",
        "OFFSET(A1,0,0,3,1)",
        "SUBTOTAL(9,A1:A3)",
        "SUMIF(A1:A3,\">1\")",
        "LOOKUP(2,A1:A3)",
        "MMULT({1,2},{1;2})",
        "_xlfn.SEQUENCE(3)",
        "CHOOSE(2,A1:A3,B1:B3)",
        "VLOOKUP(2,A1:B3,2,0)",
        "MATCH(2,A1:A3,0)",
        "COUNTIF(A1:A3,\">1\")",
        "MDETERM(A1:B2)",
        "TREND(A1:A3,B1:B3)",
        "SUMPRODUCT(A1:A3,B1:B3)",
        "ROW(A1:A3)",
        "LEN(A1:A3)",
        "ABS(A1:A3)",
        "SLOPE(A1:A3,B1:B3)",
        "CORREL(A1:A3,B1:B3)",
        "LARGE(A1:A3,1)",
        "RANK(2,A1:A3)",
        "PERCENTILE(A1:A3,0.5)",
        "SUMSQ(A1:A3)",
        "MMULT(TRANSPOSE(A1:A3),B1:B3)",
        "SUMX2MY2(A1:A3,B1:B3)",
        "INDEX(MMULT(A1:B2,D1:E2),1,1)",
        "ISNUMBER(A1:A3)",
        "N(A1:A3)",
        "AND(A1:A3>0)",
        "YEAR(A1:A3)",
        "A1:A3*2",
        "ABS(A1:A3)*2",
    ];
    let mut formulas = Vec::new();
    for fold in ["SUM", "MAX", "COUNT", "AVERAGE", "SUMSQ", "PRODUCT"] {
        for inner in nested {
            formulas.push(call(fold, &[inner.to_owned()]));
        }
    }
    let formulas: Vec<(String, String)> = formulas
        .into_iter()
        .map(|(_, xlsx)| (format!("={}", to_oracle(&xlsx)), xlsx))
        .collect();
    assert_none(&differences(&data, &formulas)?);
    Ok(())
}

/// Which error is the result when two arguments are errors, by the family of the function: the
/// operators, the functions that read numbers, texts, conditions, dates, lookups and statistics, with
/// the errors of cells in each position.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_error_of_two_error_arguments_is_the_one_of_the_oracle_in_every_family_of_functions()
-> TestResult {
    let mut data = BTreeMap::new();
    // `#N/A`, `#DIV/0!`, `#NUM!`, `#VALUE!`, `#NAME?`, `#REF!` and the `Err:504` that a call with
    // arguments that do not fit gives.
    let errors = [
        "NA()",
        "1/0",
        "SQRT(-1)",
        "VALUE(\"x\")",
        "NOSUCH(1)",
        "INDEX(L1:L2,5)",
        "ROUND(1,2,3,4)",
    ];
    for (row, text) in errors.iter().enumerate() {
        data.insert(format!("A{}", row + 1), Data::Formula(text));
    }
    data.insert("L1".to_owned(), Data::Number(1.0));
    data.insert("L2".to_owned(), Data::Number(2.0));
    let cells: Vec<String> = (1..=errors.len()).map(|row| format!("A{row}")).collect();
    let mut formulas = Vec::new();
    for first in &cells {
        for second in &cells {
            for template in [
                "{1}",
                "{1}+{2}",
                "{1}-{2}",
                "{1}*{2}",
                "{1}/{2}",
                "{1}^{2}",
                "{1}&{2}",
                "{1}={2}",
                "{1}<{2}",
                "-{1}+{2}",
                "ROUND({1},{2})",
                "MOD({1},{2})",
                "POWER({1},{2})",
                "ATAN2({1},{2})",
                "LEFT({1},{2})",
                "CONCATENATE({1},{2})",
                "IF({1},{2},0)",
                "IF(TRUE,{1},{2})",
                "IFERROR({1},{2})",
                "AND({1},{2})",
                "OR({1},{2})",
                "MAX({1},{2})",
                "MIN({1},{2})",
                "SUM({1},{2})",
                "PRODUCT({1},{2})",
                "AVERAGE({1},{2})",
                "COUNT({1},{2})",
                "SUMPRODUCT({1},{2})",
                "DATE({1},{2},1)",
                "TEXT({1},{2})",
                "VLOOKUP({1},L1:L2,{2},FALSE)",
                "MATCH({1},L1:L2,{2})",
                "INDEX(L1:L2,{1},{2})",
                "SUBSTITUTE({1},{2},\"a\")",
                "REPT({1},{2})",
                "LARGE(L1:L2,{1})+{2}",
                "CHOOSE({1},{2},3)",
                "_xlfn.SWITCH({1},{2},3)",
                "_xlfn.XLOOKUP({1},L1:L2,L1:L2,{2})",
                "COUNTIF(L1:L2,{1})+{2}",
                "SUMIF(L1:L2,{1},{2})",
            ] {
                let text = template.replace("{1}", first).replace("{2}", second);
                formulas.push((format!("={}", to_oracle(&text)), text));
            }
        }
    }
    assert_none(&differences(&data, &formulas)?);
    Ok(())
}

/// The same as [`the_error_of_two_error_arguments_is_the_one_of_the_oracle_in_every_family_of_functions`] for the other functions of two or three scalar arguments.
/// Left out, because the oracle's order is not the one of a cell read last first and it is not known: `LOOKUP`,
/// `CEILING`, `FLOOR` and a range between two cells that are errors (`SUM(A1:A2)`).
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_error_of_two_error_arguments_is_the_one_of_the_oracle_in_the_other_functions() -> TestResult
{
    let mut data = BTreeMap::new();
    for (row, text) in [
        "NA()",
        "1/0",
        "SQRT(-1)",
        "VALUE(\"x\")",
        "NOSUCH(1)",
        "INDIRECT(\"zz\")",
    ]
    .iter()
    .enumerate()
    {
        data.insert(format!("A{}", row + 1), Data::Formula(text));
    }
    data.insert("L1".to_owned(), Data::Number(1.0));
    data.insert("L2".to_owned(), Data::Number(2.0));
    let cells: Vec<String> = (1..=6).map(|row| format!("A{row}")).collect();
    let mut formulas = Vec::new();
    for first in &cells {
        for second in &cells {
            for template in [
                "RIGHT({1},{2})",
                "MID({1},{2},1)",
                "MID(\"abc\",{1},{2})",
                "FIND({1},{2})",
                "SEARCH({1},{2})",
                "REPLACE({1},{2},1,\"a\")",
                "EXACT({1},{2})",
                "COMBIN({1},{2})",
                "PERMUT({1},{2})",
                "TRUNC({1},{2})",
                "LOG({1},{2})",
                "FIXED({1},{2})",
                "DOLLAR({1},{2})",
                "QUOTIENT({1},{2})",
                "GCD({1},{2})",
                "LCM({1},{2})",
                "_xlfn.IFNA({1},{2})",
                "EDATE({1},{2})",
                "EOMONTH({1},{2})",
                "DATEDIF({1},{2},\"d\")",
                "NETWORKDAYS({1},{2})",
                "WORKDAY({1},{2})",
                "YEARFRAC({1},{2})",
                "PV({1},{2},1)",
                "FV({1},{2},1)",
                "PMT({1},{2},1)",
                "NPV({1},{2})",
                "_xlfn.BITAND({1},{2})",
                "DELTA({1},{2})",
                "SIGN({1})+{2}",
                "TIME({1},{2},0)",
                "RANK({1},L1:L2,{2})",
                "COUNTIF(L1:L2,{1})+COUNTIF(L1:L2,{2})",
                "SUMIFS(L1:L2,L1:L2,{1},L1:L2,{2})",
                "HLOOKUP({1},L1:M2,{2},FALSE)",
                "NORMDIST({1},{2},1,TRUE)",
                "NORMDIST(1,{1},{2},TRUE)",
                "BINOMDIST({1},{2},0.5,FALSE)",
                "CONVERT({1},{2},\"m\")",
                "_xlfn.TEXTJOIN({1},TRUE,{2})",
                "_xlfn.CONCAT({1},{2})",
                "_xlfn.MAXIFS(L1:L2,L1:L2,{1})+{2}",
                "ROUND({1},0)+ROUND({2},0)",
                "{1}+{2}+1",
                "AVERAGEIF(L1:L2,{1},{2})",
                "SMALL(L1:L2,{1})+LARGE(L1:L2,{2})",
                "PERCENTILE(L1:L2,{1})+{2}",
                "FORECAST({1},L1:L2,L1:L2)+{2}",
                "ISERROR({1})&{2}",
                "TEXT(1,{1})&{2}",
            ] {
                let text = template.replace("{1}", first).replace("{2}", second);
                formulas.push((format!("={}", to_oracle(&text)), text));
            }
        }
    }
    assert_none(&differences(&data, &formulas)?);
    Ok(())
}

/// `INDEX` with a position outside the range, in the forms that give one argument and two.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn index_with_a_position_outside_the_range_gives_the_error_of_the_oracle() -> TestResult {
    let mut data = BTreeMap::new();
    for (at, value) in [("L1", 1.0), ("L2", 2.0), ("M1", 3.0), ("M2", 4.0)] {
        data.insert(at.to_owned(), Data::Number(value));
    }
    let mut texts = Vec::new();
    for range in ["L1:L2", "L1:M1", "L1:M2", "L1"] {
        for arguments in [
            "5", "0", "-1", "1.5", "3", "5,1", "1,5", "0,5", "5,0", "0,0", "1,0", "0,1", "-1,1",
            "1,-1", "5,5", "2,2", "3,1", "1,3",
        ] {
            texts.push(format!("INDEX({range},{arguments})"));
            texts.push(format!("SUM(INDEX({range},{arguments}))"));
        }
    }
    let formulas: Vec<(String, String)> = texts
        .iter()
        .map(|text| (format!("={}", to_oracle(text)), text.clone()))
        .collect();
    assert_none(&differences(&data, &formulas)?);
    Ok(())
}

/// What a cell of the grid of `random_aggregates_give_the_error_and_the_bits_of_the_oracle` holds, and the area that an argument covers.
mod random_grid {
    use proptest::prelude::*;
    use proptest::strategy::ValueTree;
    use proptest::test_runner::{Config, RngAlgorithm, TestRng, TestRunner};

    use super::Data;

    pub const ROWS: usize = 6;
    pub const COLUMNS: usize = 4;

    fn cell() -> impl Strategy<Value = Option<Data>> {
        prop_oneof![
            3 => Just(None),
            4 => (1_i32..50).prop_map(|n| Some(Data::Number(f64::from(n) / 4.0))),
            1 => Just(Some(Data::Text("x"))),
            1 => Just(Some(Data::Formula("1=1"))),
            1 => Just(Some(Data::Formula("\"a\"&\"b\""))),
            1 => Just(Some(Data::Formula("NA()"))),
            1 => Just(Some(Data::Formula("1/0"))),
            1 => Just(Some(Data::Formula("SQRT(-1)"))),
            1 => Just(Some(Data::Formula("VALUE(\"x\")"))),
        ]
    }

    /// An area of the grid: its first and last row and column.
    fn area() -> impl Strategy<Value = (usize, usize, usize, usize)> {
        (0..ROWS, 0..ROWS, 0..COLUMNS, 0..COLUMNS)
            .prop_map(|(r1, r2, c1, c2)| (r1.min(r2), r1.max(r2), c1.min(c2), c1.max(c2)))
    }

    /// An argument: the text in the grammar of the oracle and in the one of XLSX.
    fn argument() -> impl Strategy<Value = (String, String)> {
        let reference = |(r1, r2, c1, c2): (usize, usize, usize, usize)| {
            let name = |c: usize, r: usize| format!("{}{}", super::letters(c), r + 1);
            if (r1, c1) == (r2, c2) {
                name(c1, r1)
            } else {
                format!("{}:{}", name(c1, r1), name(c2, r2))
            }
        };
        prop_oneof![
            6 => area().prop_map(move |a| { let t = reference(a); (t.clone(), t) }),
            2 => (area(), area()).prop_map(move |(a, b)| {
                let (a, b) = (reference(a), reference(b));
                (format!("{a}~{b}"), format!("({a},{b})"))
            }),
            1 => Just(("1".to_owned(), "1".to_owned())),
            1 => Just(("\"x\"".to_owned(), "\"x\"".to_owned())),
            1 => Just(("TRUE()".to_owned(), "TRUE".to_owned())),
        ]
    }

    /// The data of a grid and the formulas over it, from a seed.
    pub fn grid(
        seed: u8,
        formulas: usize,
        names: &[&str],
    ) -> (Vec<Option<Data>>, Vec<(String, String)>) {
        let rng = TestRng::from_seed(RngAlgorithm::ChaCha, &[seed; 32]);
        let mut runner = TestRunner::new_with_rng(Config::default(), rng);
        let cells = proptest::collection::vec(cell(), ROWS * COLUMNS)
            .new_tree(&mut runner)
            .map(|tree| tree.current())
            .unwrap_or_default();
        let generated = proptest::collection::vec(
            (0..names.len(), proptest::collection::vec(argument(), 1..4)),
            formulas,
        )
        .new_tree(&mut runner)
        .map(|tree| tree.current())
        .unwrap_or_default();
        let texts = generated
            .into_iter()
            .map(|(name, arguments)| {
                let (oracle, engine): (Vec<_>, Vec<_>) = arguments.into_iter().unzip();
                (
                    format!("={}({})", names[name], oracle.join(";")),
                    format!("{}({})", names[name], engine.join(",")),
                )
            })
            .collect();
        (cells, texts)
    }
}

/// Random areas, unions and literals over random cells with errors, text, booleans and empty cells:
/// every aggregate that folds its arguments gives the error and the bits of the oracle.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn random_aggregates_give_the_error_and_the_bits_of_the_oracle() -> TestResult {
    let names = [
        "SUM", "AVERAGE", "MAX", "MIN", "PRODUCT", "SUMSQ", "COUNT", "MEDIAN",
    ];
    let mut found = Vec::new();
    for seed in 1..=24_u8 {
        let (cells, formulas) = random_grid::grid(seed, 400, &names);
        let mut data = BTreeMap::new();
        for (index, content) in cells.into_iter().enumerate() {
            if let Some(content) = content {
                let (row, column) = (index / random_grid::COLUMNS, index % random_grid::COLUMNS);
                data.insert(format!("{}{}", letters(column), row + 1), content);
            }
        }
        for line in differences(&data, &formulas)? {
            found.push(format!("grid {seed}: {line}"));
        }
    }
    assert_none(&found);
    Ok(())
}

/// Every column of four cells over numbers, formulas that give a number, empty cells and three kinds of
/// error: `SUM` and `MAX` of the column give the error of the oracle.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn sum_and_max_of_a_column_with_errors_give_the_error_of_the_oracle() -> TestResult {
    let alphabet: [Option<Data>; 6] = [
        None,
        Some(Data::Number(2.0)),
        Some(Data::Formula("1+1")),
        Some(Data::Formula("NA()")),
        Some(Data::Formula("1/0")),
        Some(Data::Formula("SQRT(-1)")),
    ];
    let length = 4_usize;
    let mut data = BTreeMap::new();
    let mut formulas = Vec::new();
    let mut shapes = BTreeMap::new();
    for pattern in 0..alphabet.len().pow(u32::try_from(length)?) {
        let column = letters(pattern);
        let mut rest = pattern;
        let mut shown = String::new();
        for row in 0..length {
            let at = rest % alphabet.len();
            rest /= alphabet.len();
            shown.push(['_', 'N', 'F', 'a', 'b', 'c'][at]);
            if let Some(content) = &alphabet[at] {
                data.insert(format!("{column}{}", row + 1), content.clone());
            }
        }
        shapes.insert(column.clone(), shown.clone());
        for name in ["SUM", "MAX"] {
            let range = format!("{column}1:{column}{length}");
            formulas.push((format!("={name}({range})"), format!("{name}({range})")));
        }
    }
    let found: Vec<String> = differences(&data, &formulas)?
        .into_iter()
        .map(|line| {
            let column = line.split(['(', '1']).nth(1).unwrap_or_default().to_owned();
            let name = line.split('(').next().unwrap_or_default();
            let rest = line.split_once(": ").map_or("", |(_, rest)| rest);
            format!(
                "{name} {} {rest}",
                shapes.get(&column).map_or("?", String::as_str)
            )
        })
        .collect();
    assert_none(&found);
    Ok(())
}

/// The functions of two arguments of `the_error_of_a_function_of_two_or_three_arguments_is_the_one_of_the_oracle`.
const TWO_ARGUMENTS: [&str; 22] = [
    "CEILING.XCL",
    "FLOOR.XCL",
    "ROUND",
    "ROUNDUP",
    "ROUNDDOWN",
    "POWER",
    "ATAN2",
    "LOG",
    "QUOTIENT",
    "TRUNC",
    "MROUND",
    "COMBIN",
    "PERMUT",
    "SEARCH",
    "EXACT",
    "MOD",
    "LEFT",
    "RIGHT",
    "REPT",
    "FIXED",
    "FIND",
    "INDEX",
];

/// The functions of three arguments of `the_error_of_a_function_of_two_or_three_arguments_is_the_one_of_the_oracle`.
const THREE_ARGUMENTS: [&str; 10] = [
    "SUBSTITUTE",
    "REPLACE",
    "MID",
    "AND",
    "CHOOSE",
    "FIXED",
    "FIND",
    "INDEX",
    "VLOOKUP",
    "HLOOKUP",
];

/// Functions of two and three arguments whose arguments are cells with errors, numbers, text and
/// empty cells, or ranges of them: the error is the one of the oracle.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_error_of_a_function_of_two_or_three_arguments_is_the_one_of_the_oracle() -> TestResult {
    let cells = [
        Data::Formula("NA()"),
        Data::Formula("1/0"),
        Data::Formula("SQRT(-1)"),
        Data::Formula("VALUE(\"x\")"),
        Data::Number(2.0),
        Data::Number(-3.0),
        Data::Text("x"),
        Data::Formula("1=1"),
    ];
    let mut data = BTreeMap::new();
    for (row, content) in cells.iter().enumerate() {
        // Two columns that hold the same, one of them with the numbers in the other order.
        data.insert(format!("A{}", row + 1), content.clone());
        data.insert(format!("B{}", 8 - row), content.clone());
    }
    let arguments = [
        "A1", "A2", "A3", "A4", "A5", "A6", "A7", "A8", "C1", "A1:A8", "B1:B8", "A1:B2", "A5:A6",
    ];
    let mut formulas = Vec::new();
    for name in TWO_ARGUMENTS {
        for first in arguments {
            for second in arguments {
                let (oracle, engine) = call(name, &[first.to_owned(), second.to_owned()]);
                // XLSX names `CEILING.XCL` and `FLOOR.XCL` as `CEILING` and `FLOOR`.
                formulas.push((oracle, engine.replace(".XCL", "")));
            }
        }
    }
    for name in THREE_ARGUMENTS {
        for first in ["A1", "A2", "A5", "A1:A8", "B1:B8"] {
            for second in arguments {
                for third in ["A1", "A3", "A5", "B1:B8", "A1:A8", "C1"] {
                    formulas.push(call(
                        name,
                        &[first.to_owned(), second.to_owned(), third.to_owned()],
                    ));
                }
            }
        }
    }
    // `GCD` and `LCM` of single values: a negative number, a text and an error decide in the order of the arguments.
    for name in ["GCD", "LCM"] {
        for first in ["A1", "A2", "A3", "A5", "A6", "A7", "A8", "C1"] {
            for second in ["A1", "A3", "A5", "A6", "A7", "A8", "C1"] {
                formulas.push(call(name, &[first.to_owned(), second.to_owned()]));
                formulas.push(call(
                    name,
                    &[first.to_owned(), second.to_owned(), "A5".to_owned()],
                ));
            }
        }
    }
    // `LOOKUP` of a searched value that is an error in a cell.
    for first in ["A1", "A2", "A3", "A4"] {
        for second in arguments {
            formulas.push(call("LOOKUP", &[first.to_owned(), second.to_owned()]));
            for third in ["A1", "A3", "A5", "C1"] {
                formulas.push(call(
                    "LOOKUP",
                    &[first.to_owned(), second.to_owned(), third.to_owned()],
                ));
            }
        }
    }
    let mut lines = Vec::new();
    for chunk in formulas.chunks(3000) {
        lines.extend(differences(&data, chunk)?);
    }
    let found = without_open(&lines, &open_calls("oracle_error_of_a_function")?);
    assert_none(&found);
    Ok(())
}

/// Functions over two vectors of cells with errors, numbers, text and empty cells: the error is the one
/// of the oracle, for every pair of ranges of the same and of different sizes.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_error_of_a_function_over_two_vectors_is_the_one_of_the_oracle() -> TestResult {
    let cells = [
        Data::Formula("NA()"),
        Data::Formula("1/0"),
        Data::Formula("SQRT(-1)"),
        Data::Formula("VALUE(\"x\")"),
        Data::Number(2.0),
        Data::Number(-3.0),
        Data::Text("x"),
        Data::Formula("1=1"),
    ];
    let mut data = BTreeMap::new();
    for (row, content) in cells.iter().enumerate() {
        data.insert(format!("A{}", row + 1), content.clone());
        data.insert(format!("B{}", 8 - row), content.clone());
        data.insert(
            format!("C{}", row + 1),
            Data::Number(f64::from(u8::try_from(row + 1).unwrap_or(1))),
        );
    }
    let ranges = [
        "A1:A8", "B1:B8", "C1:C8", "A1:A4", "A5:A8", "B1:B4", "B5:B8", "A1:B2", "A5:A6", "B5:B6",
        "A3:A4", "A1", "A2", "A4", "A5", "A7", "C1:C4", "C5:C8", "D1:D8",
    ];
    let names = [
        "SUMPRODUCT",
        "CORREL",
        "SLOPE",
        "SUMX2MY2",
        "SUMX2PY2",
        "SUMXMY2",
        "COVAR",
        "RSQ",
        "INTERCEPT",
        "STEYX",
        "PEARSON",
        "FORECAST",
    ];
    let mut formulas = Vec::new();
    for name in names {
        for first in ranges {
            for second in ranges {
                let arguments: Vec<String> = if name == "FORECAST" {
                    vec!["2".to_owned(), first.to_owned(), second.to_owned()]
                } else {
                    vec![first.to_owned(), second.to_owned()]
                };
                formulas.push(call(name, &arguments));
            }
        }
    }
    let mut found = Vec::new();
    for (index, chunk) in formulas.chunks(3000).enumerate() {
        for line in differences(&data, chunk)? {
            found.push(format!("{index}: {line}"));
        }
    }
    assert_none(&found);
    Ok(())
}

/// The bits of a cell as `model_cell` and `oracle_cell` write them (`n:` and 16 hexadecimal digits).
fn number_bits(text: &str) -> Option<u64> {
    u64::from_str_radix(text.strip_prefix("n:")?, 16).ok()
}

/// The distance in units of the last place of two numbers of the same sign.
fn bit_distance(first: u64, second: u64) -> u64 {
    first.abs_diff(second)
}

/// `GAUSS` over random arguments: the oracle's series for each stretch of the argument (see
/// `functions/gauss.rs`) agrees to the bit on nearly all of them and to two units on all of them.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn gauss_agrees_with_the_oracle_over_random_arguments() -> TestResult {
    use proptest::prelude::*;
    use proptest::strategy::ValueTree;
    use proptest::test_runner::{Config, RngAlgorithm, TestRng, TestRunner};
    let rng = TestRng::from_seed(RngAlgorithm::ChaCha, &[11; 32]);
    let mut runner = TestRunner::new_with_rng(Config::default(), rng);
    let arguments: Vec<f64> = proptest::collection::vec(-9.0_f64..9.0, 3000)
        .new_tree(&mut runner)
        .map_err(|error| error.to_string())?
        .current();
    let mut formulas: Vec<(String, String)> = arguments
        .iter()
        .map(|x| {
            let text = format!("GAUSS({x:?})");
            (format!("={text}"), format!("_xlfn.{text}"))
        })
        .collect();
    for edge in [
        0.0, 0.999_999, 1.0, 1.000_001, 2.999_999, 3.0, 4.999_999, 5.0, 5.000_001, -1.0, -3.0, -5.0,
    ] {
        let text = format!("GAUSS({edge:?})");
        formulas.push((format!("={text}"), format!("_xlfn.{text}")));
    }
    assert_none(&beyond_tolerance(&formulas, &[])?);
    Ok(())
}

/// The formulas where the engine is further from the oracle than the units of the last place that
/// `tolerance::allowed` approves for their text, except the ones of `listed` (text and exact units),
/// which differ by exactly those units. A result that is not a number in both is always further.
fn beyond_tolerance(
    formulas: &[(String, String)],
    listed: &[(String, u64)],
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let mut found = Vec::new();
    let mut seen = Vec::new();
    for line in differences(&BTreeMap::new(), formulas)? {
        let split = line.split_once(": oracle ").and_then(|(text, rest)| {
            let (oracle, model) = rest.split_once(", model ")?;
            Some((
                text,
                bit_distance(number_bits(oracle)?, number_bits(model)?),
            ))
        });
        match split {
            Some((text, units)) => {
                if let Some(entry) = listed.iter().find(|(entry, _)| entry == text) {
                    seen.push(entry);
                    if units != entry.1 {
                        found.push(format!("{line}: listed with {} units", entry.1));
                    }
                } else if units > tolerance::allowed(text) {
                    found.push(line);
                }
            }
            None => found.push(line),
        }
    }
    for entry in listed {
        if !seen.contains(&entry) {
            found.push(format!("{} is listed and is not a difference", entry.0));
        }
    }
    Ok(found)
}

/// The error function, the normal distribution function and the quantile of the normal distribution over random
/// arguments: the engine is at most two units of the last place from the oracle, which calls the library of
/// mathematics of the platform for them (`libm` of the engine differs from it in the last place, and the tail of
/// `erfc` multiplies two exponentials); calculated with glibc, the same formulas give the oracle's bits.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_normal_distribution_functions_agree_with_the_oracle_to_two_units_of_the_last_place()
-> TestResult {
    use proptest::prelude::*;
    use proptest::strategy::ValueTree;
    use proptest::test_runner::{Config, RngAlgorithm, TestRng, TestRunner};
    let rng = TestRng::from_seed(RngAlgorithm::ChaCha, &[13; 32]);
    let mut runner = TestRunner::new_with_rng(Config::default(), rng);
    let points: Vec<f64> = proptest::collection::vec(-8.0_f64..8.0, 600)
        .new_tree(&mut runner)
        .map_err(|error| error.to_string())?
        .current();
    let probabilities: Vec<f64> = proptest::collection::vec(1e-9_f64..1.0, 600)
        .new_tree(&mut runner)
        .map_err(|error| error.to_string())?
        .current();
    let mut formulas = Vec::new();
    for x in &points {
        for text in [
            format!("ERF({x:?})"),
            format!("ERFC({x:?})"),
            format!("NORMSDIST({x:?})"),
        ] {
            formulas.push((format!("={text}"), text));
        }
    }
    for p in &probabilities {
        let text = format!("NORMSINV({p:?})");
        formulas.push((format!("={text}"), text));
    }
    assert_none(&beyond_tolerance(
        &formulas,
        &open_calls_with_units("oracle_normal")?,
    )?);
    Ok(())
}

/// The cells that the calls of `multiple_operations_give_the_values_of_the_oracle` read.
fn table_data() -> BTreeMap<String, Data> {
    let mut data = BTreeMap::new();
    for (at, content) in [
        ("A1", Data::Number(3.0)),
        ("R1", Data::Number(10.0)),
        ("R2", Data::Number(7.0)),
        ("R3", Data::Number(5.0)),
        ("B1", Data::Formula("A1*2")),
        ("D1", Data::Formula("B1+1")),
        ("C1", Data::Formula("TABLE(B1,A1,R1)")),
        ("A2", Data::Formula("A1+1")),
        ("B2", Data::Formula("A2*3")),
        ("A3", Data::Number(1.0)),
        ("A4", Data::Number(2.0)),
        ("B3", Data::Formula("A3+A4*10")),
        ("A5", Data::Number(5.0)),
        ("B5", Data::Formula("SUM(A3:A5)")),
        ("A6", Data::Formula("NA()")),
        ("B6", Data::Formula("A6+1")),
        ("X1", Data::Text("x")),
        ("A7", Data::Formula("1/0")),
        ("A8", Data::Formula("ROW()")),
        ("B8", Data::Formula("A8+A1")),
        ("A9", Data::Formula("INDIRECT(\"A1\")*2")),
        ("C9", Data::Formula("OFFSET(A1,0,0)+1")),
        ("B10", Data::Formula("A1+A1")),
        ("B11", Data::Formula("TABLE(B1,A1,R1)*2")),
        ("B12", Data::Formula("A1*A3")),
        ("A13", Data::Formula("B13")),
        ("B13", Data::Formula("A13+1")),
        ("B14", Data::Formula("IF(A1>5,\"big\",\"small\")")),
        ("B15", Data::Formula("A1&\"x\"")),
        ("A16", Data::Formula("A1")),
        ("B16", Data::Formula("A16*2")),
        ("B20", Data::Formula("SUM(A1:A3)")),
        ("B21", Data::Formula("SUM(A3:A4)")),
        ("B22", Data::Formula("SUM(A2:A4)")),
        ("B23", Data::Formula("COUNT(A2:A4)")),
        ("B24", Data::Formula("COUNTA(A2:A4)")),
        ("B25", Data::Formula("MAX(A2:A4)")),
        ("B26", Data::Formula("SUM(A3)")),
        ("B27", Data::Formula("SUM(OFFSET(A1,0,0,3,1))")),
        ("B28", Data::Formula("SUM(INDIRECT(\"A1:A3\"))")),
        ("B29", Data::Formula("SUM(OFFSET(A3,0,0,2,1))")),
        ("B30", Data::Formula("SUM(INDIRECT(\"A3:A4\"))")),
        ("B31", Data::Formula("INDEX(A1:A4,2)")),
        ("Z9", Data::Number(9.0)),
    ] {
        data.insert(at.to_owned(), content);
    }
    data
}

/// The calls of `multiple_operations_give_the_values_of_the_oracle`.
const TABLE_CALLS: &[&str] = &[
    "B1,A1,R1",
    "D1,A1,R1",
    "B2,A1,R1",
    "B3,A3,R3,A4,R2",
    "B3,A4,R2,A3,R3",
    "B3,A3,R3",
    "B3,A3",
    "B3",
    "B3,A3,R3,A4",
    "B5,A4,R1",
    "B5,A3:A5,R1",
    "A5,A5,R2",
    "R1,A5,R2",
    "B3,A3,A4",
    "B3,A3,R2+1",
    "B6,A6,R3",
    "B3,A3,A6",
    "B3,A3,X1",
    "B3,A3,X2",
    "B6,A6,A7",
    "B3,B3,R3",
    "B3,A3,R3,A3,R2",
    "C1,A1,R3",
    "A99,A1,R3",
    "B3,C99,R3",
    "B8,A1,R3",
    "B8,A8,R1",
    "A9,A1,R2",
    "C9,A1,R2",
    "B10,A1,R1",
    "B11,A1,R3",
    "B12,A1,R3,A3,R2",
    "B12,A3,R2,A1,R3",
    "B12,A1,R3,A1,R2",
    "B1,A1,B1",
    "B1,A1,D13",
    "B14,A1,R1",
    "B15,A1,X1",
    "B16,A1,R1",
    "B16,A16,R1",
    "B20,A2,R1",
    "B20,A4,R1",
    "B20,Z9,R1",
    "B21,A2,R1",
    "B21,A4,R1",
    "B21,Z9,R1",
    "B21,A3,R1,A4,R2",
    "B22,A2,R1",
    "B22,A4,R1",
    "B22,Z9,R1",
    "B22,A5,R1",
    "B23,A2,R1",
    "B24,A2,R1",
    "B25,A2,R1",
    "B26,A2,R1",
    "B20,A1,R1,A2,R2",
    "B27,A2,R1",
    "B27,Z9,R1",
    "B28,A4,R1",
    "B28,Z9,R1",
    "B29,A2,R1",
    "B29,A4,R1",
    "B29,Z9,R1",
    "B30,A2,R1",
    "B30,A4,R1",
    "B31,A2,R1",
    "B31,A5,R1",
    "B3,A1:A2,R1",
    "A1:A2,A2,R1",
    "B3,A3,R1:R2",
    "B3,A3,R3,A4,R2,A1,R1",
    "B3,A3,R3,A4,R2,A1",
];

/// `MULTIPLE.OPERATIONS` (`TABLE` in XLSX) against the oracle: replacements through chains of formulas, two
/// pairs, several kinds of argument, errors, text, circular replacements, nested calls and the ranges that
/// hold a replaced cell (`Err:504`).
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn multiple_operations_give_the_values_of_the_oracle() -> TestResult {
    let formulas: Vec<(String, String)> = TABLE_CALLS
        .iter()
        .map(|call| {
            (
                format!("=TABLE({})", call.replace(',', ";")),
                format!("TABLE({call})"),
            )
        })
        .collect();
    assert_none(&differences(&table_data(), &formulas)?);
    Ok(())
}

/// A formula of thousands of operators is calculated up to the tokens the oracle reads, and is
/// `Err:512` past them.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_formula_of_thousands_of_operators_is_calculated_as_in_the_oracle() -> TestResult {
    let formulas = [
        format!("1{}", "+1".repeat(4095)),
        format!("1{}", "+1".repeat(4096)),
        format!("{}1", "-".repeat(8190)),
        format!("{}1", "-".repeat(8191)),
        format!("1{}", "%".repeat(100)),
        format!("A1{}", "&A1".repeat(2000)),
        format!("SUM({}1)", "A1,".repeat(254)),
        format!("SUM({}1)", "A1,".repeat(255)),
        format!("SUM({{{0}1}})+SUM({{{0}1}})", "1,".repeat(2999)),
        format!("1{}+SUM({{{}1}})", "+1".repeat(2000), "1,".repeat(2092)),
        format!("1{}+SUM({{{}1}})", "+1".repeat(2000), "1,".repeat(2094)),
        format!("SUM({}1{})", "{".repeat(200), "}".repeat(200)),
        format!("1{}+", "+1".repeat(4095)),
        format!("SUM(1{}+", "+1".repeat(4096)),
        format!("SUM({{{}1}})+SUM (1)", "1,".repeat(4093)),
    ];
    match_the_oracle_over_a_text_and_numbers(&formulas.each_ref().map(String::as_str))
}
