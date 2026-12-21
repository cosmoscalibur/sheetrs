//! The data tables of XLSX, read as the formulas the office makes of them, calculate to the values
//! that the office gives (`datatable_observations.tsv`).

use std::error::Error as StdError;
use std::io::{Cursor, Write as _};

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_compile::{Data, Manifest, Now, Program, RunOptions, Scalar, Values, compile};
use sheetrs_core::{CellPos, CellRef, ValueRef, Workbook};
use zip::CompressionMethod;
use zip::write::{SimpleFileOptions, ZipWriter};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const OBSERVATIONS: &str = include_str!("../../sheetrs-testkit/data/datatable_observations.tsv");

/// The values that the oracle gives to the cells of the table of a variant.
fn observed(name: &str) -> Result<Vec<(String, f64)>, Box<dyn StdError>> {
    let mut cells = Vec::new();
    for line in OBSERVATIONS.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        if let [variant, address, "FORMULA", _, value] = fields[..]
            && variant == name
        {
            cells.push((address.to_owned(), value.parse()?));
        }
    }
    Ok(cells)
}

fn n(address: &str, value: f64) -> String {
    format!(r#"<c r="{address}"><v>{value}</v></c>"#)
}

fn f(address: &str, text: &str, value: f64) -> String {
    format!(r#"<c r="{address}"><f>{text}</f><v>{value}</v></c>"#)
}

fn table(address: &str, attributes: &str) -> String {
    format!(r#"<c r="{address}"><f t="dataTable" {attributes}/><v>0</v></c>"#)
}

fn read(rows: &str) -> Result<Workbook, Box<dyn StdError>> {
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#.to_owned()),
        ("_rels/.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#)),
        ("xl/workbook.xml", format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#)),
        ("xl/_rels/workbook.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#)),
        ("xl/worksheets/sheet1.xml", format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData></worksheet>"#)),
    ];
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    for (name, content) in &parts {
        writer.start_file(*name, options)?;
        writer.write_all(content.as_bytes())?;
    }
    Ok(sheetrs_xlsx::read(Cursor::new(
        writer.finish()?.into_inner(),
    ))?)
}

fn value_at(workbook: &Workbook, address: &str) -> Result<Option<f64>, Box<dyn StdError>> {
    let reference = CellRef::from_a1(address)?;
    let pos = CellPos {
        row: reference.row.index,
        col: reference.col.index,
    };
    let view = workbook.sheet("S1").ok_or("a sheet")?;
    Ok(view.get(pos).and_then(|cell| match cell.value {
        ValueRef::Number(number) => Some(number),
        _ => None,
    }))
}

/// The cells that the oracle gives to the table of the variant `name`, calculated again from `rows`, are the ones that
/// the table has.
fn calculates_as_the_oracle(name: &str, rows: &str) -> Result<(), Box<dyn StdError>> {
    let expected = observed(name)?;
    assert!(!expected.is_empty(), "{name} has no observed cells");
    let mut workbook = read(rows)?;
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(45_000.0),
            all: true,
        },
    )?;
    for (address, value) in expected {
        assert_eq!(
            value_at(&workbook, &address)?,
            Some(value),
            "{name} {address}"
        );
    }
    Ok(())
}

#[test]
fn a_column_data_table_calculates_as_the_oracle() -> Result<(), Box<dyn StdError>> {
    calculates_as_the_oracle(
        "column",
        &format!(
            r#"<row r="1">{}</row><row r="2">{}</row><row r="3">{}{}</row><row r="4">{}{}</row><row r="5">{}{}</row>"#,
            n("A1", 10.0),
            f("B2", "A1*2", 20.0),
            n("A3", 1.0),
            table("B3", r#"ref="B3:B5" dt2D="0" dtr="0" r1="A1""#),
            n("A4", 2.0),
            n("B4", 4.0),
            n("A5", 3.0),
            n("B5", 6.0)
        ),
    )
}

#[test]
fn a_row_data_table_calculates_as_the_oracle() -> Result<(), Box<dyn StdError>> {
    calculates_as_the_oracle(
        "row",
        &format!(
            r#"<row r="1">{}</row><row r="2">{}{}{}</row><row r="3">{}{}{}{}</row>"#,
            n("A1", 10.0),
            n("C2", 1.0),
            n("D2", 2.0),
            n("E2", 3.0),
            f("B3", "A1*2", 20.0),
            table("C3", r#"ref="C3:E3" dt2D="0" dtr="1" r1="A1""#),
            n("D3", 4.0),
            n("E3", 6.0)
        ),
    )
}

#[test]
fn a_two_dimensional_data_table_calculates_as_the_oracle() -> Result<(), Box<dyn StdError>> {
    calculates_as_the_oracle(
        "two_dimensions",
        &format!(
            r#"<row r="1">{}</row><row r="2">{}</row><row r="4">{}{}{}</row><row r="5">{}{}{}</row><row r="6">{}{}{}</row>"#,
            n("A1", 1.0),
            n("A2", 1.0),
            f("B4", "A1+A2", 2.0),
            n("C4", 1.0),
            n("D4", 2.0),
            n("B5", 10.0),
            table("C5", r#"ref="C5:D6" dt2D="1" dtr="1" r1="A1" r2="A2""#),
            n("D5", 12.0),
            n("B6", 20.0),
            n("C6", 21.0),
            n("D6", 22.0)
        ),
    )
}

/// The compiled workbook of a data table whose formula, `A1*2+D1`, reads the cell `D1` apart from the axis `A3:A5`,
/// with the axis and `D1` as inputs and the table as the output.
fn compiled_table() -> Result<sheetrs_compile::Compiled, Box<dyn StdError>> {
    let rows = format!(
        r#"<row r="1">{}{}</row><row r="2">{}</row><row r="3">{}{}</row><row r="4">{}{}</row><row r="5">{}{}</row><row r="9">{}</row>"#,
        n("A1", 10.0),
        n("D1", 3.0),
        f("B2", "A1*2+D1", 23.0),
        n("A3", 1.0),
        table("B3", r#"ref="B3:B5" dt2D="0" dtr="0" r1="A1""#),
        n("A4", 2.0),
        n("B4", 7.0),
        n("A5", 3.0),
        n("B5", 9.0),
        n("A9", 99.0)
    );
    let mut workbook = read(&rows)?;
    let manifest = Manifest::from_json(
        br#"{"version": 1,
             "inputs": [{"ref": "S1!A3:A5"}, {"ref": "S1!D1"}],
             "outputs": [{"ref": "S1!B3:B5"}]}"#,
    )?;
    Ok(compile(&mut workbook, Some(&manifest), None)?)
}

/// The column of the table that a run of `compiled` with the `inputs` gives.
fn run_table(
    compiled: &sheetrs_compile::Compiled,
    inputs: &str,
) -> Result<Vec<f64>, Box<dyn StdError>> {
    let options = RunOptions {
        now: Some(Now::Serial(45_000.5)),
        seed: Some(1),
        all: false,
    };
    let values = Values::from_json(inputs.as_bytes())?;
    let outputs = Program::load(&compiled.payload)?.run(&values, &options)?;
    let Some((_, Data::Table(rows))) = outputs.0.first() else {
        return Err("no table".into());
    };
    rows.iter()
        .map(|row| match row[0] {
            Scalar::Number(number) => Ok(number),
            _ => Err("not a number".into()),
        })
        .collect()
}

/// The formula that the table substitutes into stays in the compiled workbook.
#[test]
fn compiled_data_table_keeps_the_formula_it_substitutes_into() -> Result<(), Box<dyn StdError>> {
    let kept = sheetrs_compile::workbook_of(&compiled_table()?.payload)?;
    let view = kept.sheet("S1").ok_or("a sheet")?;
    assert!(view.get(CellPos { row: 1, col: 1 }).is_some());
    Ok(())
}

#[test]
fn compiled_data_table_prunes_the_constant_nothing_reads() -> Result<(), Box<dyn StdError>> {
    let kept = sheetrs_compile::workbook_of(&compiled_table()?.payload)?;
    let view = kept.sheet("S1").ok_or("a sheet")?;
    assert!(view.get(CellPos { row: 8, col: 0 }).is_none());
    Ok(())
}

/// A data table in a compiled workbook gives, for each set of inputs, the formula that it substitutes
/// into evaluated at each of its axis values: `A1*2+D1` at the axis 1, 2 and 3 with `D1` of 3 is 5, 7 and 9.
#[test]
fn compiled_data_table_gives_the_formula_at_each_axis_value() -> Result<(), Box<dyn StdError>> {
    assert_eq!(run_table(&compiled_table()?, "{}")?, [5.0, 7.0, 9.0]);
    Ok(())
}

#[test]
fn compiled_data_table_follows_an_input_of_its_axis() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        run_table(&compiled_table()?, r#"{"S1!A4": 5}"#)?,
        [5.0, 13.0, 9.0]
    );
    Ok(())
}

#[test]
fn compiled_data_table_follows_an_input_that_the_formula_reads_apart_from_its_axis()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(
        run_table(&compiled_table()?, r#"{"S1!D1": 100}"#)?,
        [102.0, 104.0, 106.0]
    );
    Ok(())
}

#[test]
fn compiled_data_table_follows_the_inputs_of_its_axis_and_of_the_formula_together()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(
        run_table(&compiled_table()?, r#"{"S1!A3:A5": [4, 5, 6], "S1!D1": 1}"#)?,
        [9.0, 11.0, 13.0]
    );
    Ok(())
}
