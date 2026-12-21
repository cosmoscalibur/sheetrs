//! The workbook that an artifact writes out of its embedded file: the file with the inputs put in
//! and every formula calculated, with what no calculation reads (styles, validations, notes and
//! the other parts of the package) carried as it was.

use std::io::{Cursor, Read, Write};

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_compile::{
    Book, BookFormat, Now, Program, RunOptions, Values, compile, read_book, write_book,
};
use sheetrs_core::{Cell, CellPos, CellRef, Formula, Validation, ValidationKind, Value, Workbook};

mod paths;

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn at(address: &str) -> Result<CellPos, Box<dyn std::error::Error>> {
    let reference = CellRef::from_a1(address)?;
    Ok(CellPos {
        row: reference.row.index,
        col: reference.col.index,
    })
}

const NOTES: &str = "<comments><authors><author>a</author></authors><commentList><comment ref=\"A1\" authorId=\"0\"><text><t>note A1</t></text></comment></commentList></comments>";
const SHAPES: &str = "<xml xmlns:v=\"v\" xmlns:x=\"x\"><v:shape id=\"A1\"><x:ClientData ObjectType=\"Note\"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>";
const SHEET_RELS: &str = "<Relationships><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments1.xml\"/><Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/vmlDrawing1.vml\"/></Relationships>";

fn unique_path(stem: &str, format: BookFormat) -> std::path::PathBuf {
    paths::unique_path(stem, format.extension())
}

fn options() -> RunOptions {
    RunOptions {
        now: Some(Now::Serial(46_000.5)),
        seed: Some(1),
        all: false,
    }
}

/// A workbook with a style, a validation and formulas that read the inputs, calculated.
fn styled() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let percent = workbook.style_for_format("0.00%");
    let mut builder = workbook.sheet_builder("S");
    for (address, value) in [("A1", 0.25), ("A2", 2.0)] {
        builder.set(
            at(address)?,
            &Cell {
                value: Value::Number(value),
                formula: None,
                stale: false,
            },
        )?;
    }
    builder.set_cell_style(at("A1")?, percent);
    for (address, body) in [("B1", "A1*A2"), ("B2", "SUM(A1:A2)+B1")] {
        builder.set(
            at(address)?,
            &Cell {
                value: Value::Number(0.0),
                formula: Some(Formula::Text(body.to_owned())),
                stale: true,
            },
        )?;
    }
    let mut list = Validation::new(vec![(at("C1")?, at("C3")?)], ValidationKind::List);
    list.items = vec!["yes".to_owned(), "no".to_owned()];
    builder.add_validation(list);
    builder.finish();
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(46_000.5),
            all: true,
        },
    )?;
    Ok(workbook)
}

/// The file of `workbook` in `format`, with a note and its drawing in the package when it is XLSX.
fn file_of(workbook: &Workbook, format: BookFormat) -> Result<Book, Box<dyn std::error::Error>> {
    let path = unique_path("book", format);
    write_book(workbook, format, &path)?;
    let mut bytes = std::fs::read(&path)?;
    std::fs::remove_file(&path)?;
    if format == BookFormat::Xlsx {
        bytes = with_parts(
            &bytes,
            &[
                ("xl/comments1.xml", NOTES),
                ("xl/drawings/vmlDrawing1.vml", SHAPES),
                ("xl/worksheets/_rels/sheet1.xml.rels", SHEET_RELS),
            ],
        )?;
    }
    Ok(Book {
        format,
        sheet: String::new(),
        bytes,
    })
}

fn with_parts(bytes: &[u8], added: &[(&str, &str)]) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let mut source = zip::ZipArchive::new(Cursor::new(bytes))?;
    let mut target = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    for index in 0..source.len() {
        let mut file = source.by_index(index)?;
        let name = file.name()?.into_owned();
        let mut content = Vec::new();
        file.read_to_end(&mut content)?;
        target.start_file(name, options)?;
        target.write_all(&content)?;
    }
    for (name, text) in added {
        target.start_file(*name, options)?;
        target.write_all(text.as_bytes())?;
    }
    Ok(target.finish()?.into_inner())
}

fn part(bytes: &[u8], name: &str) -> Result<Option<Vec<u8>>, Box<dyn std::error::Error>> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes))?;
    let Ok(mut file) = archive.by_name(name) else {
        return Ok(None);
    };
    let mut content = Vec::new();
    file.read_to_end(&mut content)?;
    Ok(Some(content))
}

fn written(workbook: &Workbook, format: BookFormat) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let path = unique_path("book_out", format);
    write_book(workbook, format, &path)?;
    let bytes = std::fs::read(&path)?;
    std::fs::remove_file(&path)?;
    Ok(bytes)
}

/// The values that the book written holds, read back from the file: the inputs put in and the formulas that read them calculated.
fn values_of_written_book(
    format: BookFormat,
) -> Result<Vec<Option<Value>>, Box<dyn std::error::Error>> {
    let book = file_of(&styled()?, format)?;
    let compiled = compile(&mut read_book(&book)?, None, Some(book.clone()))?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values::from_json(br#"{"S!A1": 0.5, "S!A2": 8}"#)?;
    let whole = program.run_book(&inputs, &options())?;
    let back = read_book(&Book {
        format,
        sheet: String::new(),
        bytes: written(&whole, format)?,
    })?;
    ["A1", "A2", "B1", "B2"]
        .into_iter()
        .map(|address| {
            Ok(back.sheet("S").and_then(|sheet| {
                sheet
                    .get(at(address).ok()?)
                    .map(|cell| cell.to_cell().value)
            }))
        })
        .collect()
}

/// `A1*A2` is 0.5 * 8 and `SUM(A1:A2)+B1` is 0.5 + 8 + 4.
fn assert_written_book_holds_the_inputs_and_their_formulas(format: BookFormat) -> TestResult {
    assert_eq!(
        values_of_written_book(format)?,
        [0.5, 8.0, 4.0, 12.5].map(|number| Some(Value::Number(number)))
    );
    Ok(())
}

#[test]
fn xlsx_book_written_holds_the_inputs_put_in_and_the_formulas_calculated() -> TestResult {
    assert_written_book_holds_the_inputs_and_their_formulas(BookFormat::Xlsx)
}

#[test]
fn ods_book_written_holds_the_inputs_put_in_and_the_formulas_calculated() -> TestResult {
    assert_written_book_holds_the_inputs_and_their_formulas(BookFormat::Ods)
}

/// The book of `styled`, compiled with its file embedded, and the file.
fn compiled_with_the_file() -> Result<(Book, sheetrs_compile::Compiled), Box<dyn std::error::Error>>
{
    let book = file_of(&styled()?, BookFormat::Xlsx)?;
    let compiled = compile(&mut read_book(&book)?, None, Some(book.clone()))?;
    Ok((book, compiled))
}

/// The XLSX file that the artifact of `compiled_with_the_file` writes with the input `S!A1` put in.
fn written_with_the_file() -> Result<(Book, Vec<u8>), Box<dyn std::error::Error>> {
    let (book, compiled) = compiled_with_the_file()?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values::from_json(br#"{"S!A1": 0.5}"#)?;
    let out = written(&program.run_book(&inputs, &options())?, BookFormat::Xlsx)?;
    Ok((book, out))
}

/// The compiled form holds no validations.
#[test]
fn the_compiled_form_holds_no_validations() -> TestResult {
    let (_, compiled) = compiled_with_the_file()?;
    let pruned = sheetrs_compile::workbook_of(&compiled.payload)?;
    assert_eq!(pruned.sheet("S").expect("sheet").validations(), []);
    Ok(())
}

/// The compiled form holds no parts of the package.
#[test]
fn the_compiled_form_holds_no_parts_of_the_package() -> TestResult {
    let (_, compiled) = compiled_with_the_file()?;
    let pruned = sheetrs_compile::workbook_of(&compiled.payload)?;
    assert!(
        pruned
            .opaque()
            .is_none_or(|package| package.parts.is_empty())
    );
    Ok(())
}

/// The parts of the package that no calculation reads, and the styles.
const CARRIED_PARTS: [&str; 4] = [
    "xl/comments1.xml",
    "xl/drawings/vmlDrawing1.vml",
    "xl/worksheets/_rels/sheet1.xml.rels",
    "xl/styles.xml",
];

/// The parts of the package that no calculation reads, and the styles, are in the book that the artifact writes.
#[test]
fn xlsx_book_written_carries_the_parts_of_the_package() -> TestResult {
    let (_, out) = written_with_the_file()?;
    for name in CARRIED_PARTS {
        assert!(part(&out, name)?.is_some(), "{name} is missing");
    }
    Ok(())
}

/// The parts that the book written carries are the ones the file held.
#[test]
fn xlsx_book_written_carries_the_parts_of_the_package_as_the_file_held_them() -> TestResult {
    let (book, out) = written_with_the_file()?;
    for name in CARRIED_PARTS {
        assert!(
            part(&out, name)? == part(&book.bytes, name)?,
            "{name} differs"
        );
    }
    Ok(())
}

#[test]
fn xlsx_book_written_carries_the_number_formats_of_the_file() -> TestResult {
    let (_, out) = written_with_the_file()?;
    let back = read_book(&Book {
        format: BookFormat::Xlsx,
        sheet: String::new(),
        bytes: out,
    })?;
    assert_eq!(back.number_format_of(0, at("A1")?), "0.00%");
    Ok(())
}

#[test]
fn xlsx_book_written_carries_the_validations_of_the_file() -> TestResult {
    let (_, out) = written_with_the_file()?;
    let back = read_book(&Book {
        format: BookFormat::Xlsx,
        sheet: String::new(),
        bytes: out,
    })?;
    assert_eq!(back.sheet("S").expect("sheet").validations().len(), 1);
    Ok(())
}

/// A workbook of delimited text has one sheet and the file written is its text with the inputs
/// put in.
#[test]
fn csv_book_written_is_the_text_with_the_inputs_put_in() -> TestResult {
    let book = Book {
        format: BookFormat::Csv,
        sheet: "S".to_owned(),
        bytes: b"1,2\n3,4\n".to_vec(),
    };
    let manifest = sheetrs_compile::Manifest::from_json(
        br#"{"version": 1, "inputs": {"refs": ["S!A1"]}, "outputs": {"refs": ["S!A2"]}}"#,
    )?;
    let compiled = compile(&mut read_book(&book)?, Some(&manifest), Some(book.clone()))?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values::from_json(br#"{"S!A1": 9}"#)?;
    let got = written(&program.run_book(&inputs, &options())?, BookFormat::Csv)?;
    assert_eq!(String::from_utf8(got)?, "9,2\n3,4\n");
    Ok(())
}

/// A workbook with a formula that no output reads: the book written holds that formula calculated
/// too, since the artifact that carries the file writes the whole workbook.
#[test]
fn book_written_has_every_formula_calculated() -> TestResult {
    let book = file_of(&styled()?, BookFormat::Xlsx)?;
    let manifest = sheetrs_compile::Manifest::from_json(
        br#"{"version": 1, "inputs": {"refs": ["S!A1"]}, "outputs": {"refs": ["S!B1"]}}"#,
    )?;
    let compiled = compile(&mut read_book(&book)?, Some(&manifest), Some(book.clone()))?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values::from_json(br#"{"S!A1": 0.5}"#)?;
    let got = written(&program.run_book(&inputs, &options())?, BookFormat::Xlsx)?;
    // `B2` is the formula that no output reads.
    let back = read_book(&Book {
        format: BookFormat::Xlsx,
        sheet: String::new(),
        bytes: got,
    })?;
    assert_eq!(
        back.sheet("S")
            .and_then(|sheet| sheet.get(at("B2").ok()?).map(|cell| cell.to_cell().value)),
        Some(Value::Number(0.5 + 2.0 + 1.0))
    );
    Ok(())
}

/// An input given empty empties its cell in the book written.
#[test]
fn input_given_empty_is_empty_in_the_book_written() -> TestResult {
    let book = file_of(&styled()?, BookFormat::Xlsx)?;
    let compiled = compile(&mut read_book(&book)?, None, Some(book.clone()))?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values::from_json(br#"{"S!A2": null}"#)?;
    let out = program.run_book(&inputs, &options())?;
    assert_eq!(
        out.sheet("S")
            .and_then(|sheet| sheet.get(at("A2").ok()?).map(|cell| cell.to_cell().value)),
        Some(Value::Empty)
    );
    Ok(())
}
