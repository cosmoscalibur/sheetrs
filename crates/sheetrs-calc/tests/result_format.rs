//! The number format that a calculation gives the cells of its formulas.

use std::error::Error;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{
    Cell, CellPos, Formula, Iteration, Locale, Overrides, Settings, Value, Workbook,
};

const fn options() -> Options {
    Options {
        now: Clock::Fixed(46_000.5),
        all: true,
    }
}

const fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

/// A workbook with a date in `A1`, an amount of money in `A2`, a percentage in `A3`, a plain
/// number in `A4` and `formulas` from `B1` down.
fn book(formulas: &[&str]) -> Result<Workbook, Box<dyn Error>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for row in 0..4 {
        sheet.set(at(row, 0), &cell(Value::Number(2.0), None))?;
    }
    for (row, formula) in (0..).zip(formulas) {
        sheet.set(at(row, 1), &cell(Value::Empty, Some(formula)))?;
    }
    sheet.finish();
    for (row, code) in [(0, "YYYY-MM-DD"), (1, "[$€-407] #,##0.00"), (2, "0%")] {
        let style = workbook.style_for_format(code);
        workbook.set_cell_style(0, at(row, 0), style);
    }
    Ok(workbook)
}

fn cell(value: Value, formula: Option<&str>) -> Cell {
    Cell {
        value,
        formula: formula.map(|text| Formula::Text(text.to_owned())),
        stale: formula.is_some(),
    }
}

/// The number format of each formula of `formulas` after a calculation.
fn formats(formulas: &[&str]) -> Result<Vec<String>, Box<dyn Error>> {
    let mut workbook = book(formulas)?;
    recalculate(&mut workbook, options())?;
    Ok((0..)
        .take(formulas.len())
        .map(|row| workbook.number_format_of(0, at(row, 1)).to_owned())
        .collect())
}

#[test]
fn a_function_of_dates_money_or_rates_gives_its_format() -> Result<(), Box<dyn Error>> {
    let found = formats(&[
        "DATE(2024,1,2)",
        "TIME(1,2,3)",
        "PMT(0.1,5,100)",
        "RATE(5,-30,100)",
    ])?;
    assert_eq!(
        found,
        [
            "MM/DD/YY",
            "HH:MM:SS AM/PM",
            "[$$-409]#,##0.00;[RED]-[$$-409]#,##0.00",
            "0.00%",
        ]
    );
    Ok(())
}

#[test]
fn an_operator_passes_on_the_format_that_the_office_passes_on() -> Result<(), Box<dyn Error>> {
    let found = formats(&["A1+1", "A2*A4", "A4/A2", "A3+1", "A1-A1", "A4+1", "-A1"])?;
    assert_eq!(
        found,
        [
            "MM/DD/YY",
            "[$€-407] #,##0.00",
            "General",
            "0.00%",
            "General",
            "General",
            "General",
        ]
    );
    Ok(())
}

#[test]
fn an_aggregate_takes_the_format_of_a_corner_of_its_first_range() -> Result<(), Box<dyn Error>> {
    let found = formats(&["SUM(A1:A2)", "AVERAGE(A1:A2)", "SUM(A4,A1)", "MAX(A3:A4)"])?;
    assert_eq!(
        found,
        ["[$€-407] #,##0.00", "YYYY-MM-DD", "General", "0.00%"]
    );
    Ok(())
}

#[test]
fn a_branch_gives_the_format_of_the_one_taken() -> Result<(), Box<dyn Error>> {
    let found = formats(&[
        "IF(A4>1,A1,A3)",
        "IF(A4>5,A1,A3)",
        "IFERROR(1/0,A2)",
        "CHOOSE(2,A1,A3)",
        "_xlfn.IFS(A4>5,A1,A4>1,A3)",
        "_xlfn.SWITCH(A4,1,A1,2,A2)",
        "_xlfn.SWITCH(A4,1,A1,A3)",
    ])?;
    assert_eq!(
        found,
        [
            "YYYY-MM-DD",
            "0%",
            "[$€-407] #,##0.00",
            "0%",
            "0%",
            "[$€-407] #,##0.00",
            "0%",
        ]
    );
    Ok(())
}

#[test]
fn a_reader_takes_the_format_that_the_same_calculation_gave() -> Result<(), Box<dyn Error>> {
    let found = formats(&["B2+1", "DATE(2024,1,2)"])?;
    assert_eq!(found, ["MM/DD/YY", "MM/DD/YY"]);
    Ok(())
}

#[test]
fn a_result_without_format_takes_away_the_one_of_the_result_before() -> Result<(), Box<dyn Error>> {
    let mut workbook = book(&["IF(A4>1,TODAY(),0.5)"])?;
    recalculate(&mut workbook, options())?;
    workbook.set_result(0, at(3, 0), &Value::Number(0.0))?;
    recalculate(&mut workbook, options())?;
    assert_eq!(workbook.number_format_of(0, at(0, 1)), "General");
    Ok(())
}

#[test]
fn a_time_and_a_cell_of_no_format_are_written_with_the_clock_of_12_hours()
-> Result<(), Box<dyn Error>> {
    let mut workbook = book(&["TIME(1,2,3)", "B1+1", "B1+A4"])?;
    workbook.set_overrides(Overrides {
        locale: Some(Locale::from_tag("es-CO")?),
        ..Overrides::default()
    });
    recalculate(&mut workbook, options())?;
    let found = [0, 1, 2].map(|row| workbook.number_format_of(0, at(row, 1)).to_owned());
    assert_eq!(found, ["HH:MM:SS", "HH:MM:SS", "HH:MM:SS AM/PM"]);
    Ok(())
}

#[test]
fn a_volatile_condition_gives_the_format_of_the_branch_that_gave_the_value()
-> Result<(), Box<dyn Error>> {
    let formulas = vec!["IF(RAND()>0.5,DATE(2024,1,2),1)"; 64];
    let mut workbook = book(&formulas)?;
    recalculate(&mut workbook, options())?;
    for row in 0..64 {
        let pos = at(row, 1);
        let value = workbook
            .sheets()
            .next()
            .and_then(|view| view.get(pos).map(|cell| cell.to_cell().value));
        let wanted = if value == Some(Value::Number(1.0)) {
            "General"
        } else {
            "MM/DD/YY"
        };
        assert_eq!(workbook.number_format_of(0, pos), wanted, "row {row}");
    }
    Ok(())
}

#[test]
fn a_function_inside_an_operator_or_an_aggregate_gives_what_the_office_gives()
-> Result<(), Box<dyn Error>> {
    let found = formats(&[
        "SUM(A1+1)",
        "INDEX(A2:A3,1)+1",
        "SUM(OFFSET(A1,1,0))",
        "-TODAY()",
        "-A2",
        "IF(1,A2*1)",
        "IFERROR(A2*1,0)",
    ])?;
    assert_eq!(
        found,
        [
            "General",
            "[$€-407] #,##0.00",
            "[$€-407] #,##0.00",
            "MM/DD/YY",
            "General",
            "[$€-407] #,##0.00",
            "[$$-409]#,##0.00;[RED]-[$$-409]#,##0.00",
        ]
    );
    Ok(())
}

#[test]
fn a_later_round_of_a_loop_takes_away_the_format_of_an_earlier_one() -> Result<(), Box<dyn Error>> {
    let mut workbook = book(&["IF(B2<3,TODAY(),0.5)", "IF(B1>1,5,B2)"])?;
    workbook.set_settings(Settings {
        iteration: Iteration {
            enabled: true,
            ..Settings::default().iteration
        },
        ..Settings::default()
    });
    recalculate(&mut workbook, options())?;
    assert_eq!(workbook.number_format_of(0, at(0, 1)), "General");
    Ok(())
}

#[test]
fn precision_as_shown_rounds_with_the_format_of_the_result() -> Result<(), Box<dyn Error>> {
    let mut workbook = book(&["PMT(0.1,7,100)"])?;
    workbook.set_settings(Settings {
        precision_as_shown: true,
        ..Settings::default()
    });
    recalculate(&mut workbook, options())?;
    let value = workbook
        .sheets()
        .next()
        .and_then(|view| view.get(at(0, 1)).map(|cell| cell.to_cell().value));
    assert_eq!(value, Some(Value::Number(-20.54)));
    Ok(())
}

#[test]
fn the_written_book_holds_the_format_of_the_result() -> Result<(), Box<dyn Error>> {
    let mut workbook = book(&["DATE(2024,1,2)"])?;
    recalculate(&mut workbook, options())?;
    let mut xlsx = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut xlsx)?;
    let mut ods = std::io::Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut ods)?;
    xlsx.set_position(0);
    ods.set_position(0);
    for again in [sheetrs_xlsx::read(xlsx)?, sheetrs_ods::read(ods)?] {
        assert_eq!(again.number_format_of(0, at(0, 1)), "MM/DD/YY");
    }
    Ok(())
}

#[test]
fn a_result_that_is_text_takes_no_format_from_the_cells_it_reads() -> Result<(), Box<dyn Error>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("Sheet1");
    sheet.set(at(0, 0), &cell(Value::Text("abc".into()), None))?;
    for (row, formula) in (0..).zip(["A1", "IF(1;A1)", "IF(0;A1;\"\")"]) {
        sheet.set(at(row, 1), &cell(Value::Empty, Some(formula)))?;
    }
    sheet.finish();
    let money = workbook.style_for_format("#,##0");
    workbook.set_cell_style(0, at(0, 0), money);
    recalculate(&mut workbook, options())?;
    for row in 0..3 {
        assert_eq!(workbook.number_format_of(0, at(row, 1)), "General", "{row}");
    }
    Ok(())
}

/// The formats that the office gave each formula of `result_format_inputs.txt`, over cells of each
/// format, as `observe_result_format.py` wrote them.
const OBSERVED: &str = include_str!("../../sheetrs-testkit/data/result_format_observations.tsv");

/// The cells that the observations read, `A1` to `A10`.
const INPUTS: [(&str, f64); 10] = [
    ("0.00", 2.5),
    ("YYYY-MM-DD", 45_000.0),
    ("HH:MM:SS", 0.5),
    ("0%", 0.25),
    ("[$€-407] #,##0.00", 3.0),
    ("# ?/?", 0.5),
    ("0.00E+00", 100.0),
    ("BOOLEAN", 1.0),
    ("General", 7.0),
    ("YYYY-MM-DD HH:MM", 45_000.5),
];

#[test]
fn the_formats_of_the_results_are_the_ones_the_office_gives() -> Result<(), Box<dyn Error>> {
    let rows: Vec<Vec<&str>> = OBSERVED
        .lines()
        .map(|line| line.split('\t').collect())
        .collect();
    let mut differences = Vec::new();
    for (column, tag) in [(1, "en-US"), (2, "es-CO")] {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Sheet1");
        for (row, (_, value)) in (0..).zip(INPUTS) {
            sheet.set(at(row, 0), &cell(Value::Number(value), None))?;
        }
        for (row, fields) in (0..).zip(&rows) {
            sheet.set(at(row, 1), &cell(Value::Empty, Some(fields[0])))?;
        }
        sheet.finish();
        for (row, (code, _)) in (0..).zip(INPUTS) {
            let style = workbook.style_for_format(code);
            workbook.set_cell_style(0, at(row, 0), style);
        }
        workbook.set_overrides(Overrides {
            locale: Some(Locale::from_tag(tag)?),
            ..Overrides::default()
        });
        recalculate(&mut workbook, options())?;
        for (row, fields) in (0..).zip(&rows) {
            // The file writes the codes in lower case and with escapes.
            let found = workbook
                .number_format_of(0, at(row, 1))
                .replace("[$-409]", "")
                .replace('\\', "");
            if !found.eq_ignore_ascii_case(fields[column]) {
                differences.push(format!(
                    "{tag} {}: {found} for {}",
                    fields[0], fields[column]
                ));
            }
        }
    }
    assert_eq!(differences, Vec::<String>::new());
    Ok(())
}
