//! The workbook that an artifact writes out of its embedded file: the file with the inputs put in
//! and every formula calculated, with what no calculation reads (styles, validations, notes and
//! the other parts of the package) carried as it was.

use std::io::{Cursor, Read, Write};

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_compile::{
    Book, BookFormat, Program, RunOptions, Values, compile, read_book, write_book,
};
use sheetrs_core::{Cell, CellPos, CellRef, Formula, Validation, ValidationKind, Value, Workbook};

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

/// A path of its own for each call, since the tests run side by side.
fn unique_path(stem: &str, format: BookFormat) -> std::path::PathBuf {
    static NEXT: std::sync::atomic::AtomicUsize = std::sync::atomic::AtomicUsize::new(0);
    let count = NEXT.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
    // The identifier of the process is not available under WASI.
    let stamp = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map_or(0, |elapsed| elapsed.as_nanos());
    // The standard library knows no directory for temporary files under WASI.
    let directory = if cfg!(target_os = "wasi") {
        std::path::PathBuf::from("/tmp")
    } else {
        std::env::temp_dir()
    };
    directory.join(format!("{stem}_{stamp}_{count}.{}", format.extension()))
}

fn options() -> RunOptions {
    RunOptions {
        now: Clock::Fixed(46_000.5),
        seed: Some(1),
        locale: None,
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

/// The bytes of the book written by the workbook that the flow without compiling gives: the file
/// read, the inputs put in, and every formula calculated.
fn reference_bytes(
    book: &Book,
    changes: &[(&str, f64)],
    format: BookFormat,
) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let mut workbook = read_book(book)?;
    for (address, value) in changes {
        workbook.set_result(0, at(address)?, &Value::Number(*value))?;
    }
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(46_000.5),
            all: true,
        },
    )?;
    written(&workbook, format)
}

fn written(workbook: &Workbook, format: BookFormat) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let path = unique_path("book_out", format);
    write_book(workbook, format, &path)?;
    let bytes = std::fs::read(&path)?;
    std::fs::remove_file(&path)?;
    Ok(bytes)
}

/// The book that a compiled artifact writes is, byte by byte, the one that the flow without
/// compiling writes, in each format that holds a workbook.
fn compiled_book_is_the_uncompiled_book(format: BookFormat) -> TestResult {
    let book = file_of(&styled()?, format)?;
    let compiled = compile(&mut read_book(&book)?, None, Some(book.clone()))?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values::from_json(br#"{"S!A1": 0.5, "S!A2": 8}"#)?;
    let whole = program.run_book(&inputs, &options())?;
    let got = written(&whole, format)?;
    let want = reference_bytes(&book, &[("A1", 0.5), ("A2", 8.0)], format)?;
    assert!(got == want, "the books written differ");
    // The inputs changed something: the book written is not the one that was embedded.
    assert_ne!(got, book.bytes);
    Ok(())
}

#[test]
fn compiled_xlsx_book_is_the_uncompiled_book() -> TestResult {
    compiled_book_is_the_uncompiled_book(BookFormat::Xlsx)
}

#[test]
fn compiled_ods_book_is_the_uncompiled_book() -> TestResult {
    compiled_book_is_the_uncompiled_book(BookFormat::Ods)
}

/// What the compiled form leaves out is in the book that the artifact writes: the styles, the
/// validations and the parts of the package that no calculation reads, as the file held them.
#[test]
fn xlsx_book_written_carries_what_the_compiled_form_leaves_out() -> TestResult {
    let book = file_of(&styled()?, BookFormat::Xlsx)?;
    let compiled = compile(&mut read_book(&book)?, None, Some(book.clone()))?;
    // The compiled form holds no styles, validations or notes.
    let pruned = sheetrs_compile::workbook_of(&compiled.payload)?;
    assert_eq!(pruned.sheet("S").expect("sheet").validations(), []);
    assert!(
        pruned
            .opaque()
            .is_none_or(|package| package.parts.is_empty())
    );
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values::from_json(br#"{"S!A1": 0.5}"#)?;
    let out = written(&program.run_book(&inputs, &options())?, BookFormat::Xlsx)?;
    for name in [
        "xl/comments1.xml",
        "xl/drawings/vmlDrawing1.vml",
        "xl/worksheets/_rels/sheet1.xml.rels",
        "xl/styles.xml",
    ] {
        assert!(
            part(&out, name)? == part(&book.bytes, name)?,
            "{name} differs"
        );
        assert!(part(&out, name)?.is_some(), "{name} is missing");
    }
    let back = read_book(&Book {
        format: BookFormat::Xlsx,
        sheet: String::new(),
        bytes: out,
    })?;
    assert_eq!(back.number_format_of(0, at("A1")?), "0.00%");
    assert_eq!(back.sheet("S").expect("sheet").validations().len(), 1);
    Ok(())
}

/// A workbook of delimited text has one sheet and the file written is its text with the inputs
/// put in, the same as the flow without compiling gives.
#[test]
fn compiled_csv_book_is_the_uncompiled_book() -> TestResult {
    let book = Book {
        format: BookFormat::Csv,
        sheet: "S".to_owned(),
        bytes: b"1,2\n3,4\n".to_vec(),
    };
    let manifest = sheetrs_compile::Manifest::from_json(
        br#"{"version": 2, "inputs": [{"ref": "S!A1"}], "outputs": [{"ref": "S!A2"}]}"#,
    )?;
    let compiled = compile(&mut read_book(&book)?, Some(&manifest), Some(book.clone()))?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values::from_json(br#"{"S!A1": 9}"#)?;
    let got = written(&program.run_book(&inputs, &options())?, BookFormat::Csv)?;
    let want = reference_bytes(&book, &[("A1", 9.0)], BookFormat::Csv)?;
    assert!(got == want, "the books written differ");
    assert!(String::from_utf8(got)?.starts_with("9,2"));
    Ok(())
}

/// A workbook with a formula that no output reads: the book written holds that formula calculated
/// too, since the artifact that carries the file writes the whole workbook.
#[test]
fn book_written_has_every_formula_calculated() -> TestResult {
    let book = file_of(&styled()?, BookFormat::Xlsx)?;
    let manifest = sheetrs_compile::Manifest::from_json(
        br#"{"version": 2, "inputs": [{"ref": "S!A1"}], "outputs": [{"ref": "S!B1"}]}"#,
    )?;
    let compiled = compile(&mut read_book(&book)?, Some(&manifest), Some(book.clone()))?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values::from_json(br#"{"S!A1": 0.5}"#)?;
    let got = written(&program.run_book(&inputs, &options())?, BookFormat::Xlsx)?;
    let want = reference_bytes(&book, &[("A1", 0.5)], BookFormat::Xlsx)?;
    assert!(got == want, "the books written differ");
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
