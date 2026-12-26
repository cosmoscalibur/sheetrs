use std::error::Error as StdError;
use std::fs::File;

use sheetrs_core::{Cell, CellPos, CellRef, ErrorKind, Formula, Value, Workbook};
use sheetrs_csv::{
    Charset, Contents, FormulaCells, FormulaFields, Options, QuotedFields, Spaces, SpecialNumbers,
    TextQuotes, WriteOptions,
};
use sheetrs_testkit::case::{
    self, Case, CellInput, CellValue, Format, Op, Read, SheetSpec, TextFilter,
};
use sheetrs_testkit::compare::Leniency;
use sheetrs_testkit::crafted::{self, Package};
use sheetrs_testkit::oracle;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");

fn filter(options: &Options) -> TextFilter {
    let mut filter = TextFilter::comma_separated();
    filter.separator = u32::from(options.separator);
    filter.delimiter = options.delimiter.map_or(0, u32::from);
    filter.quoted_fields = match options.quoted_fields {
        QuotedFields::Detected => case::QuotedFields::Detected,
        QuotedFields::Text => case::QuotedFields::Text,
    };
    filter.charset = options.charset.code();
    filter.special_numbers = match options.special_numbers {
        SpecialNumbers::Text => case::SpecialNumbers::Text,
        SpecialNumbers::Detected => case::SpecialNumbers::Detected,
    };
    filter.formula_fields = match options.formula_fields {
        FormulaFields::Text => case::FormulaFields::Text,
        FormulaFields::Evaluated => case::FormulaFields::Evaluated,
    };
    filter.spaces = match options.spaces {
        Spaces::Kept => case::Spaces::Kept,
        Spaces::Trimmed => case::Spaces::Trimmed,
    };
    filter
}

fn assert_reads_as_the_oracle(
    group: &str,
    options: &Options,
    files: &[(String, Vec<u8>, &str)],
) -> Result<(), Box<dyn StdError>> {
    let packages: Vec<Package> = files
        .iter()
        .enumerate()
        .map(|(index, (name, content, range))| Package {
            name: name.clone(),
            bytes: content.clone(),
            // The oracle names the sheet of a text file after the file.
            sheet: format!("{group}_{index}"),
            range: (*range).to_owned(),
        })
        .collect();
    let options = options.clone();
    crafted::assert_reads_as_the_oracle(
        DIR,
        group,
        "csv",
        Some(&filter(&options)),
        &packages,
        move |path| {
            let stem = path
                .rsplit('/')
                .next()
                .and_then(|file| file.strip_suffix(".csv"))
                .ok_or("a file name")?;
            Ok(sheetrs_csv::read(File::open(path)?, stem, &options)?)
        },
        |_: &CellValue, _: Option<&Cell>| Leniency::Strict,
    )
}

fn field_files(fields: &[&str]) -> Vec<(String, Vec<u8>, &'static str)> {
    fields
        .iter()
        .map(|field| {
            (
                format!("field[{field}]"),
                format!("{field}\n").into_bytes(),
                "A1:A1",
            )
        })
        .collect()
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn fields_past_the_edge_of_the_sheet_are_read_as_the_oracle_reads_them()
-> Result<(), Box<dyn StdError>> {
    let wide: Vec<String> = (0..16_390).map(|number| number.to_string()).collect();
    let tall: Vec<String> = (0..1_048_580).map(|number| number.to_string()).collect();
    let files = vec![
        (
            "columns".to_owned(),
            wide.join(",").into_bytes(),
            "XFB1:XFD1",
        ),
        (
            "rows".to_owned(),
            tall.join("\n").into_bytes(),
            "A1048575:A1048576",
        ),
    ];
    assert_reads_as_the_oracle("edge", &Options::comma_separated(), &files)
}

/// A cell of an exported sheet: what the oracle is given, and the value it shows as.
struct Exported {
    address: String,
    input: CellInput,
    value: Value,
}

fn constant(address: &str, input: CellInput, value: Value) -> Exported {
    Exported {
        address: address.to_owned(),
        input,
        value,
    }
}

fn number_cell(address: &str, number: f64) -> Exported {
    constant(address, CellInput::Number(number), Value::Number(number))
}

fn text_cell(address: &str, text: &str) -> Exported {
    constant(
        address,
        CellInput::Text(text.to_owned()),
        Value::Text(text.into()),
    )
}

fn formula_cell(address: &str, formula: &str, value: Value) -> Exported {
    constant(address, CellInput::Text(formula.to_owned()), value)
}

/// Numbers of every magnitude and number of digits, from a fixed sequence.
fn spread_numbers() -> Vec<f64> {
    let mut state: u64 = 0x2545_F491_4F6C_DD1D;
    let mut next = move || {
        state ^= state << 13;
        state ^= state >> 7;
        state ^= state << 17;
        state
    };
    let mut numbers = Vec::new();
    for digits in 1_usize..=17 {
        for exponent in -16_i32..=18 {
            let mut mantissa = String::new();
            for place in 0..digits {
                // The first digit is not zero.
                let digit = u8::try_from(next() % 10).unwrap_or(0);
                mantissa.push(char::from(
                    b'0' + if place == 0 { digit.max(1) } else { digit },
                ));
            }
            let text = format!("{}.{}e{exponent}", &mantissa[..1], &mantissa[1..]);
            if let Ok(number) = text.parse::<f64>() {
                numbers.push(if next() % 5 == 0 { -number } else { number });
            }
        }
    }
    numbers.extend([
        0.0,
        5e-324,
        f64::MAX,
        1e15,
        1e16,
        1e-4,
        1e-9,
        1e-10,
        999_999_999_999_999.9,
    ]);
    numbers
}

fn number_sheet(numbers: &[f64]) -> Vec<Exported> {
    numbers
        .iter()
        .enumerate()
        .map(|(row, number)| number_cell(&format!("A{}", row + 1), *number))
        .collect()
}

fn text_sheet() -> Vec<Exported> {
    let texts = [
        "plain",
        "with,comma",
        "with \"quote\"",
        "line\nbreak",
        " lead",
        "trail ",
        "123",
        "TRUE",
        "a;b",
        "tab\there",
        "\'apos",
        "\u{e9} \u{f1} \u{1f600}",
        "  ",
        "\"",
        "-",
        "1,5",
        "#N/A",
    ];
    texts
        .iter()
        .enumerate()
        .map(|(row, text)| text_cell(&format!("A{}", row + 1), text))
        .collect()
}

fn shape_sheet() -> Vec<Exported> {
    vec![
        number_cell("B2", 1.0),
        text_cell("D2", "x"),
        formula_cell("A4", "=TRUE()", Value::Bool(true)),
        formula_cell("B4", "=FALSE()", Value::Bool(false)),
        formula_cell("C4", "=1/0", Value::Error(ErrorKind::DivZero)),
        formula_cell("D4", "=NA()", Value::Error(ErrorKind::Na)),
        formula_cell("E4", "=\"\"", Value::Text("".into())),
        formula_cell(
            "A6",
            "=SQRT(-1)",
            Value::Error(ErrorKind::Other("Err:502".into())),
        ),
        number_cell("F7", 2.0),
    ]
}

/// Options of the writer over those the dialog starts with.
fn write_options(
    separator: char,
    delimiter: char,
    quote_all_text: bool,
    byte_order_mark: bool,
) -> WriteOptions {
    WriteOptions {
        separator,
        delimiter: Some(delimiter),
        text_quotes: if quote_all_text {
            TextQuotes::Always
        } else {
            TextQuotes::WhenNeeded
        },
        byte_order_mark,
        ..WriteOptions::default()
    }
}

/// The separator and delimiter of an export, as the oracle is given them and as the writer is.
fn formats() -> Vec<(&'static str, &'static str, WriteOptions)> {
    vec![
        (
            "comma",
            "44,34,76,1,,1033,false,true,true,false,false,0",
            write_options(',', '"', false, false),
        ),
        (
            "semicolon",
            "59,34,76,1,,1033,false,true,true,false,false,0",
            write_options(';', '"', false, false),
        ),
        (
            "tab",
            "9,39,76,1,,1033,false,true,true,false,false,0",
            write_options('\t', '\'', false, false),
        ),
        (
            "quoted",
            "44,34,76,1,,1033,true,true,true,false,false,0",
            write_options(',', '"', true, false),
        ),
        (
            "bom",
            "44,34,76,1,,1033,false,true,true,false,false,0,false,true",
            write_options(',', '"', false, true),
        ),
    ]
}

/// The text export writes what `LibreOffice` writes: byte for byte.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_text_export_is_the_one_the_oracle_writes() -> Result<(), Box<dyn StdError>> {
    let sheets: Vec<(&str, Vec<Exported>)> = vec![
        ("numbers", number_sheet(&spread_numbers())),
        ("texts", text_sheet()),
        ("shape", shape_sheet()),
    ];
    let mut cases = Vec::new();
    let mut expected = Vec::new();
    for (sheet_name, cells) in &sheets {
        for (format_name, options, write_options) in &formats() {
            let name = format!("{sheet_name}_{format_name}");
            let path = format!("{DIR}/export_{name}.csv");
            cases.push(Case {
                name: name.clone(),
                sheets: vec![SheetSpec {
                    name: "S1".to_owned(),
                    cells: cells
                        .iter()
                        .map(|cell| (cell.address.clone(), cell.input.clone()))
                        .collect(),
                }],
                ops: vec![Op::SaveAs {
                    format: Format::Csv,
                    path: path.clone(),
                    filter_options: Some((*options).to_owned()),
                }],
                reads: vec![Read {
                    sheet: "S1".to_owned(),
                    range: "A1:A1".to_owned(),
                }],
            });
            let mut workbook = Workbook::new();
            let mut sheet = workbook.sheet_builder("S1");
            for cell in cells {
                let at = CellRef::from_a1(&cell.address)?;
                let formula = match &cell.input {
                    CellInput::Text(text) if text.starts_with('=') => {
                        Some(Formula::Text(text.clone()))
                    }
                    _ => None,
                };
                sheet.set(
                    CellPos {
                        row: at.row.index,
                        col: at.col.index,
                    },
                    &Cell {
                        value: cell.value.clone(),
                        formula,
                        stale: false,
                    },
                )?;
            }
            sheet.finish();
            let mut written = Vec::new();
            sheetrs_csv::write(&workbook, 0, write_options, &mut written)?;
            expected.push((name, path, written));
        }
    }
    oracle::run(&cases)?.into_observed()?;
    let mut differences = Vec::new();
    for (name, path, ours) in expected {
        let theirs = std::fs::read(&path)?;
        if theirs != ours {
            let (a, b) = (
                String::from_utf8_lossy(&theirs),
                String::from_utf8_lossy(&ours),
            );
            let line = a.lines().zip(b.lines()).position(|(x, y)| x != y);
            let input = line.and_then(|at| spread_numbers().get(at).copied());
            differences.push(format!(
                "{name}: input {input:?} first differing line {line:?}: oracle {:?}, written {:?}",
                line.and_then(|at| a.lines().nth(at)),
                line.and_then(|at| b.lines().nth(at))
            ));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

/// A cell of the sheets that the options of the export are compared on: its sheet and address,
/// what the oracle is given (a formula in the grammar of the API), its number format, and the
/// formula and value of the model.
struct Optioned {
    sheet: usize,
    address: &'static str,
    input: CellInput,
    format: Option<&'static str>,
    formula: Option<&'static str>,
    value: Value,
}

fn optioned_number(address: &'static str, value: f64, format: Option<&'static str>) -> Optioned {
    Optioned {
        sheet: 0,
        address,
        input: CellInput::Number(value),
        format,
        formula: None,
        value: Value::Number(value),
    }
}

fn optioned_text(address: &'static str, value: &str, format: Option<&'static str>) -> Optioned {
    Optioned {
        sheet: 0,
        address,
        input: CellInput::Text(value.to_owned()),
        format,
        formula: None,
        value: Value::Text(value.into()),
    }
}

fn optioned_formula(
    (sheet, address): (usize, &'static str),
    api: &str,
    model: &'static str,
    value: Value,
) -> Optioned {
    Optioned {
        sheet,
        address,
        input: CellInput::Text(api.to_owned()),
        format: None,
        formula: Some(model),
        value,
    }
}

/// Numbers and texts with number formats, formulas of every kind of result, characters outside
/// ASCII and Latin-1, and a formula that reads another sheet.
fn optioned_cells() -> Vec<Optioned> {
    let mut second = optioned_text("A1", "second", None);
    second.sheet = 1;
    vec![
        optioned_number("A1", 1234.5, Some("#,##0.00")),
        optioned_number("A2", 45_000.0, Some("YYYY-MM-DD")),
        optioned_number("A3", 0.25, Some("0%")),
        optioned_formula((0, "A4"), "=A1*2", "A1*2", Value::Number(2469.0)),
        optioned_text(
            "A5",
            "h\u{e9}llo \u{20ac} \u{4e2d} \u{1f600} \u{160} \u{f181}\u{f18d}\u{f18f}\u{f190}\u{f19d} \u{f17f}\u{f1a0}\u{f041}\u{f0ff}\u{f100}\u{f101}\u{f1ff}\u{f200}",
            None,
        ),
        optioned_formula((0, "A6"), "=TRUE()", "TRUE()", Value::Bool(true)),
        optioned_number("A7", 1.5, None),
        optioned_formula((0, "A8"), "=\"x,y\"", "\"x,y\"", Value::Text("x,y".into())),
        optioned_number(
            "A9",
            -1234.5,
            Some("[$$-409]#,##0.00;[RED]-[$$-409]#,##0.00"),
        ),
        optioned_text("A10", "  sp  ", None),
        optioned_formula((0, "A11"), "=1/0", "1/0", Value::Error(ErrorKind::DivZero)),
        optioned_number("A12", 45_000.5, Some("MM/DD/YYYY HH:MM")),
        optioned_number("A13", 0.5, Some("HH:MM:SS")),
        optioned_number("A14", 25.5, Some("[HH]:MM")),
        optioned_number("A15", 0.125, Some("0.00%")),
        optioned_number("A16", 1.5, Some("# ?/?")),
        optioned_number("A17", -3.0, Some("0;(0)")),
        optioned_number("A18", 3.0, Some("0.00\" kg\"")),
        optioned_text("A19", "text", Some("\"<\"@\">\"")),
        optioned_number("A20", 1.25, Some("0.0E+00")),
        optioned_formula(
            (0, "A21"),
            "=SUM(A1;A7)",
            "SUM(A1,A7)",
            Value::Number(1236.0),
        ),
        optioned_number("A22", 1e20, None),
        optioned_text("A23", "a\"b", None),
        optioned_number("A24", 45_000.0, Some("MM/DD/YY")),
        optioned_text("B1", "b", None),
        second,
        optioned_formula((2, "A1"), "=$First.A7", "First!A7", Value::Number(1.5)),
    ]
}

const OPTIONED_SHEETS: [&str; 3] = ["First", "Sec ond", "Third"];

/// The workbook of [`optioned_cells`] in the model.
fn optioned_workbook() -> Result<Workbook, Box<dyn StdError>> {
    let cells = optioned_cells();
    let mut workbook = Workbook::new();
    let styles: Vec<Option<u32>> = cells
        .iter()
        .map(|cell| cell.format.map(|code| workbook.style_for_format(code)))
        .collect();
    for (index, name) in OPTIONED_SHEETS.iter().enumerate() {
        let mut sheet = workbook.sheet_builder(*name);
        for (cell, style) in cells.iter().zip(&styles) {
            if cell.sheet != index {
                continue;
            }
            let at = CellRef::from_a1(cell.address)?;
            let pos = CellPos {
                row: at.row.index,
                col: at.col.index,
            };
            sheet.set(
                pos,
                &Cell {
                    value: cell.value.clone(),
                    formula: cell.formula.map(|text| Formula::Text(text.to_owned())),
                    stale: false,
                },
            )?;
            if let Some(style) = style {
                sheet.set_cell_style(pos, *style);
            }
        }
        sheet.finish();
    }
    Ok(workbook)
}

/// The options of the dialog of the export, as the oracle is given them and as the writer is.
fn export_options() -> Vec<(&'static str, &'static str, WriteOptions)> {
    let base = WriteOptions::default();
    let raw = WriteOptions {
        contents: Contents::AsEdited,
        ..base
    };
    let mut options = vec![
        (
            "shown",
            "44,34,76,1,,1033,false,true,true,false,false,0",
            base,
        ),
        (
            "raw",
            "44,34,76,1,,1033,false,true,false,false,false,0",
            raw,
        ),
        (
            "formulas",
            "44,34,76,1,,1033,false,true,true,true,false,0",
            WriteOptions {
                formula_cells: FormulaCells::Formulas,
                ..base
            },
        ),
        (
            "formulas_raw",
            "44,34,76,1,,1033,false,true,false,true,false,0",
            WriteOptions {
                formula_cells: FormulaCells::Formulas,
                ..raw
            },
        ),
        (
            "formulas_quoted",
            "44,34,76,1,,1033,true,true,true,true,false,0",
            WriteOptions {
                formula_cells: FormulaCells::Formulas,
                text_quotes: TextQuotes::Always,
                ..base
            },
        ),
        (
            "quoted_raw",
            "44,34,76,1,,1033,true,true,false,false,false,0",
            WriteOptions {
                text_quotes: TextQuotes::Always,
                ..raw
            },
        ),
        (
            "no_delimiter",
            "44,,76,1,,1033,false,true,true,false,false,0",
            WriteOptions {
                delimiter: None,
                ..base
            },
        ),
        (
            "semicolon",
            "59,34,76,1,,1033,false,true,true,false,false,0",
            WriteOptions {
                separator: ';',
                ..base
            },
        ),
    ];
    // The tokens of the import, the language and a character set by its name write what the
    // options the dialog starts with write.
    for (name, filter) in [
        ("language", "44,34,76,1,,9226,false,true,true,false,false,0"),
        ("no_language", "44,34,76,1,,,false,true,true,false,false,0"),
        (
            "special_off",
            "44,34,76,1,,1033,false,false,true,false,false,0",
        ),
        ("trimmed", "44,34,76,1,,1033,false,true,true,false,true,0"),
        (
            "evaluated",
            "44,34,76,1,,1033,false,true,true,false,false,0,true",
        ),
        (
            "scientific_off",
            "44,34,76,1,,1033,false,true,true,false,false,0,false,false,false",
        ),
        (
            "charset_name",
            "44,34,UTF-8,1,,1033,false,true,true,false,false,0",
        ),
        (
            "charset_other_name",
            "44,34,MS_1252,1,,1033,false,true,true,false,false,0",
        ),
    ] {
        options.push((name, filter, base));
    }
    options.extend(charset_options());
    options
}

/// The character sets of the export, with and without the option of a byte order mark.
fn charset_options() -> Vec<(&'static str, &'static str, WriteOptions)> {
    let charset = |charset, byte_order_mark| WriteOptions {
        charset,
        byte_order_mark,
        ..WriteOptions::default()
    };
    vec![
        (
            "windows_1252",
            "44,34,1,1,,1033,false,true,true,false,false,0",
            charset(Charset::Windows1252, false),
        ),
        (
            "ascii",
            "44,34,11,1,,1033,false,true,true,false,false,0",
            charset(Charset::Ascii, false),
        ),
        (
            "latin1",
            "44,34,12,1,,1033,false,true,true,false,false,0",
            charset(Charset::Latin1, false),
        ),
        (
            "latin1_bom",
            "44,34,12,1,,1033,false,true,true,false,false,0,false,true",
            charset(Charset::Latin1, true),
        ),
        (
            "utf16",
            "44,34,65535,1,,1033,false,true,true,false,false,0",
            charset(Charset::Utf16, false),
        ),
        (
            "utf16_bom",
            "44,34,65535,1,,1033,false,true,true,false,false,0,false,true",
            charset(Charset::Utf16, true),
        ),
    ]
}

/// The options of the dialog of the export write what `LibreOffice` writes with them, byte for
/// byte. The token of the sheets picks them: `N` the sheet `N`, in a file named
/// `<stem>-<sheet>.<extension>`, and `-1` every sheet, a file each, named the same way.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_export_options_write_what_the_oracle_writes_with_them() -> Result<(), Box<dyn StdError>> {
    let cells = optioned_cells();
    let mut ops = Vec::new();
    for cell in &cells {
        if let Some(format) = cell.format {
            ops.push(Op::SetNumberFormat {
                sheet: OPTIONED_SHEETS[cell.sheet].to_owned(),
                range: cell.address.to_owned(),
                format: format.to_owned(),
            });
        }
    }
    let workbook = optioned_workbook()?;
    let mut expected = Vec::new();
    for (name, options, write_options) in export_options() {
        let path = format!("{DIR}/options_{name}.csv");
        ops.push(Op::SaveAs {
            format: Format::Csv,
            path: path.clone(),
            filter_options: Some(options.to_owned()),
        });
        let mut written = Vec::new();
        sheetrs_csv::write(&workbook, 0, &write_options, &mut written)?;
        expected.push((name.to_owned(), path, written));
    }
    let base = WriteOptions::default();
    let formulas = WriteOptions {
        formula_cells: FormulaCells::Formulas,
        ..base
    };
    for (name, options, token, sheets) in [
        ("second", "false", "2", vec![1]),
        ("all", "false", "-1", vec![0, 1, 2]),
        ("third", "true", "3", vec![2]),
    ] {
        ops.push(Op::SaveAs {
            format: Format::Csv,
            path: format!("{DIR}/options_{name}.csv"),
            filter_options: Some(format!(
                "44,34,76,1,,1033,false,true,true,{options},false,{token}"
            )),
        });
        let write_options = if options == "true" { formulas } else { base };
        for sheet in sheets {
            let mut written = Vec::new();
            sheetrs_csv::write(&workbook, sheet, &write_options, &mut written)?;
            let file = format!("{DIR}/options_{name}-{}.csv", OPTIONED_SHEETS[sheet]);
            expected.push((format!("{name}_{sheet}"), file, written));
        }
    }
    let case = Case {
        name: "options".to_owned(),
        sheets: OPTIONED_SHEETS
            .iter()
            .enumerate()
            .map(|(index, name)| SheetSpec {
                name: (*name).to_owned(),
                cells: cells
                    .iter()
                    .filter(|cell| cell.sheet == index)
                    .map(|cell| (cell.address.to_owned(), cell.input.clone()))
                    .collect(),
            })
            .collect(),
        ops,
        reads: vec![Read {
            sheet: "First".to_owned(),
            range: "A1:A1".to_owned(),
        }],
    };
    oracle::run(&[case])?.into_observed()?;
    let mut differences = Vec::new();
    for (name, path, ours) in expected {
        let theirs = std::fs::read(&path)?;
        if theirs != ours {
            differences.push(format!(
                "{name}:\noracle  {:?}\nwritten {:?}",
                String::from_utf8_lossy(&theirs),
                String::from_utf8_lossy(&ours)
            ));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

/// In a workbook whose locale is `es-CO`, the numbers of the format General are written with its
/// decimal comma, as the office started in `es-CO` writes them.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn exported_numbers_follow_the_locale() -> Result<(), Box<dyn StdError>> {
    let numbers = [1.5, 1e-7, 1.234_567_890_123_456_8e17, -2.25, 3.0];
    let path = format!("{DIR}/locale_es_co.csv");
    let case = Case {
        name: "locale".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells: number_sheet(&numbers)
                .into_iter()
                .map(|cell| (cell.address, cell.input))
                .collect(),
        }],
        ops: vec![Op::SaveAs {
            format: Format::Csv,
            path: path.clone(),
            filter_options: Some("44,34,76,1,,1033,false,true,true,false,false,0".to_owned()),
        }],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: "A1:A1".to_owned(),
        }],
    };
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (row, number) in numbers.iter().enumerate() {
        sheet.set(
            CellPos {
                row: u32::try_from(row)?,
                col: 0,
            },
            &Cell {
                value: Value::Number(*number),
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    workbook.set_overrides(sheetrs_core::Overrides {
        locale: Some(sheetrs_core::Locale::from_tag("es-CO")?),
        ..sheetrs_core::Overrides::default()
    });
    oracle::run_in_locale(&[case], Some("es-CO"))?.into_observed()?;
    let mut written = Vec::new();
    sheetrs_csv::write(&workbook, 0, &WriteOptions::default(), &mut written)?;
    assert_eq!(
        String::from_utf8_lossy(&std::fs::read(&path)?),
        String::from_utf8_lossy(&written)
    );
    Ok(())
}

/// In a workbook whose locale is `es-CO`, saved formulas separate arguments with `;`, write the
/// decimal comma and separate the columns of an inline array with `.`, as the office does.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn exported_formulas_are_in_the_syntax_of_the_locale() -> Result<(), Box<dyn StdError>> {
    // The formula as the model holds it and as it is typed into the office.
    let formulas = [
        ("SUM(B1,1.5)", "=SUM(B1;1.5)"),
        ("SUM({1.5,2;3,4})", "=SUM({1.5;2|3;4})"),
        ("IF(B1>0.5,1.5,\"a,b\")", "=IF(B1>0.5;1.5;\"a,b\")"),
        ("1.5&\"a.b\"", "=1.5&\"a.b\""),
        ("-2.5E-30", "=-2.5E-30"),
        ("SUM((1,2),3)", "=SUM((1;2);3)"),
    ];
    let path = format!("{DIR}/locale_formulas_es_co.csv");
    let mut cells = std::collections::BTreeMap::new();
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (row, (held, typed)) in formulas.iter().enumerate() {
        cells.insert(
            format!("A{}", row + 1),
            sheetrs_testkit::case::CellInput::Text((*typed).to_owned()),
        );
        sheet.set(
            CellPos {
                row: u32::try_from(row)?,
                col: 0,
            },
            &Cell {
                value: Value::Number(0.0),
                formula: Some(Formula::Text((*held).into())),
                stale: false,
            },
        )?;
    }
    sheet.finish();
    workbook.set_overrides(sheetrs_core::Overrides {
        locale: Some(sheetrs_core::Locale::from_tag("es-CO")?),
        ..sheetrs_core::Overrides::default()
    });
    let case = Case {
        name: "locale_formulas".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells,
        }],
        ops: vec![Op::SaveAs {
            format: Format::Csv,
            path: path.clone(),
            filter_options: Some("44,34,76,1,,1033,false,true,true,true,false,0".to_owned()),
        }],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: "A1:A1".to_owned(),
        }],
    };
    oracle::run_in_locale(&[case], Some("es-CO"))?.into_observed()?;
    let options = WriteOptions {
        formula_cells: FormulaCells::Formulas,
        ..WriteOptions::default()
    };
    let mut written = Vec::new();
    sheetrs_csv::write(&workbook, 0, &options, &mut written)?;
    assert_eq!(
        String::from_utf8_lossy(&std::fs::read(&path)?),
        String::from_utf8_lossy(&written)
    );
    Ok(())
}

/// The year of the moment of the import, which a date without a year takes.
fn current_year() -> Result<i64, Box<dyn StdError>> {
    let days = i64::try_from(
        std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)?
            .as_secs()
            / 86_400,
    )?;
    let shifted = days + 719_468;
    let era = shifted.div_euclid(146_097);
    let day_of_era = shifted.rem_euclid(146_097);
    let year_of_era =
        (day_of_era - day_of_era / 1_460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
    let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    Ok(year_of_era + era * 400 + i64::from((5 * day_of_year + 2) / 153 >= 10))
}

/// Every year from -1000 to -1, with its first day and the 29th of February, which the filter
/// reads as the dates of the Julian calendar, without a year 0.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn dates_before_year_one_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    let fields: Vec<String> = (1..=1000)
        .flat_map(|year| [format!("-{year:04}-01-01"), format!("-{year:04}-02-29")])
        .collect();
    let borrowed: Vec<&str> = fields.iter().map(String::as_str).collect();
    assert_reads_as_the_oracle(
        "early_dates",
        &Options::comma_separated(),
        &field_files(&borrowed),
    )
}

/// The languages of the filter that have a table, with the number that the filter takes for them.
const LANGUAGES: &[(&str, u32)] = &[
    ("en-US", 1033),
    ("en-GB", 2057),
    ("de-DE", 1031),
    ("fr-FR", 1036),
    ("es-ES", 1034),
    ("es-CO", 9226),
    ("es-MX", 2058),
    ("pt-BR", 1046),
    ("ja-JP", 1041),
];

/// Fields whose reading depends on the language: separators, order of dates, currency.
const LOCALIZED: &[&str] = &[
    "1,5",
    "1.5",
    "1.000,5",
    "1,000.5",
    "1 000,5",
    "1 000.5",
    "1.000",
    "1,000",
    "1\u{a0}000,5",
    "1\u{202f}000,5",
    "12.345.678",
    "12,345,678",
    "1.5e3",
    "1,5e3",
    "50%",
    "50 %",
    "1.5%",
    "1,5%",
    "€1",
    "1 €",
    "$1",
    "£1",
    "R$ 1",
    "R$1",
    "￥1",
    "1.234,56 €",
    "(1,5)",
    "(1.5)",
    "-1,5",
    "-1.5",
    "TRUE",
    "WAHR",
    "VRAI",
    "VERDADEIRO",
    "31/12/2020",
    "12/31/2020",
    "1/2/2020",
    "31.12.2020",
    "31-12-2020",
    "12-31-2020",
    "2020/12/31",
    "2020.12.31",
    "2020-12-31",
    "2020年12月31日",
    "31.12.",
    "31/12",
    "12:30",
    "12:30:45,5",
    "12:30:45.5",
    "12:30 PM",
    "12:30 p. m.",
    "1.1.2020",
    "1.1.20",
    "1/1/20",
    "5. März 2020",
    "5 mars 2020",
    "5 de marzo de 2020",
    "March 5, 2020",
    "Mar 5 2020",
    "5-Mar-2020",
    "5 Mar 2020",
    "5 March 2020",
    "5 marzo 2020",
    "marzo 5 2020",
    "5-marzo-2020",
    "Mar 2020",
    "mars 2020",
    "März 2020",
    "5-März-2020",
    "WAHR",
    "FALSCH",
    "FAUX",
    "VERDADERO",
    "FALSO",
    "Wahr",
    "5.März.2020",
];

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn special_numbers_are_read_as_the_oracle_reads_them_in_every_language()
-> Result<(), Box<dyn StdError>> {
    let mut failures = Vec::new();
    for (tag, code) in LANGUAGES {
        for detected in [SpecialNumbers::Text, SpecialNumbers::Detected] {
            let options = Options {
                separator: '|',
                special_numbers: detected,
                locale: sheetrs_core::Locale::from_tag(tag)?,
                current_year: Some(current_year()?),
                ..Options::comma_separated()
            };
            let mut filter = filter(&options);
            filter.language = *code;
            let packages: Vec<Package> = LOCALIZED
                .iter()
                .enumerate()
                .map(|(index, field)| Package {
                    name: format!("{tag} {detected:?} field[{field}]"),
                    bytes: format!("{field}\n").into_bytes(),
                    sheet: format!("lang_{tag}_{detected:?}_{index}"),
                    range: "A1:A1".to_owned(),
                })
                .collect();
            let group = format!("lang_{tag}_{detected:?}");
            let reader_options = options.clone();
            let outcome = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
                crafted::assert_reads_as_the_oracle(
                    DIR,
                    &group,
                    "csv",
                    Some(&filter),
                    &packages,
                    move |path| {
                        let stem = path
                            .rsplit('/')
                            .next()
                            .and_then(|name| name.strip_suffix(".csv"))
                            .unwrap_or("S");
                        Ok(sheetrs_csv::read(File::open(path)?, stem, &reader_options)?)
                    },
                    |_, _| Leniency::Strict,
                )
            }));
            match outcome {
                Err(payload) => {
                    let text = payload
                        .downcast_ref::<String>()
                        .cloned()
                        .or_else(|| payload.downcast_ref::<&str>().map(ToString::to_string))
                        .unwrap_or_default();
                    failures.push(text);
                }
                Ok(Err(error)) => failures.push(error.to_string()),
                Ok(Ok(())) => {}
            }
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
    Ok(())
}
