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

/// Fields on their own, which the filter reads as numbers or as text.
const FIELDS: &[&str] = &[
    "1",
    "-1",
    "+1",
    "1.5",
    ".5",
    "1.",
    "1e3",
    "1E3",
    "1e+3",
    "007",
    "1 000",
    " 1",
    "1 ",
    "0x10",
    "NaN",
    "inf",
    "1e999",
    "-1e999",
    "#N/A",
    "TRUE",
    "true",
    "False",
    "=1+1",
    "-",
    "+",
    "'1",
    "1_000",
    "-0",
    "+0",
    "1e",
    "1e+",
    "--1",
    "+-1",
    "1.5.5",
    "abc",
    "00",
    "0.0",
    "1e-3",
    "-.5",
    "+.5e1",
    "٣",
    "１",
    "1d3",
    "1E3.5",
    "01/02/2020",
    "12:30",
    "50%",
    "$1.50",
    "1/2",
    "Jan 1",
    "1:00 PM",
    "(1)",
    "2020-1-2",
    "TRUE()",
    "#DIV/0!",
    "Err:502",
    "- 1",
    "1 e5",
    "1e 5",
    "+ 1",
    " +1",
    "1 1",
    "1\u{a0}",
    "\u{2003}1",
    "\u{3000}1",
    "1\u{a0}\u{a0}",
    "\u{a0}",
    "1\u{2009}",
    "\u{2009}1",
    "\u{200b}1",
    "1\t",
    "\t1",
    "\u{b}1",
    "\u{85}1",
    "\u{2028}1",
    "+\u{a0}1",
    "-\u{a0}1",
    "1e-999",
    "1e-400",
    "4.9e-324",
    "1.7976931348623157e308",
    "1.8e308",
    "123456789012345678901234567890",
    "0.30000000000000004",
    "9007199254740993",
    "0123",
    "00.50",
    "-007",
    "1e5",
    "1E-5",
    "1e+05",
    "1.e5",
    ".e5",
    "=",
    "é",
    "日本",
    "😀",
    "a\u{0}b",
    "1\u{0}",
    "   ",
    "\t",
];

const DATES: &[&str] = &[
    "2020-01-02",
    "2020-01-02T12:30:00",
    "2020-01-02T12:30",
    "2020-01-02Z",
    "20200102",
    "2020-13-01",
    "1900-02-29",
    "0001-01-01",
    "2020-01-02 ",
    " 2020-01-02",
    "-2020-01-02",
    "12020-01-02",
    "2020-01-02T12:30:00Z",
    "2020-01-02T12:30:00+01:00",
    "2020-01-02T12:30:00.5",
    "2020-01-02t12:30:00",
    "2020-02-30",
    "9999-12-31",
    "10000-01-01",
    "1899-12-30",
    "2020-00-01",
    "2020-1-02",
    "20-01-02",
    "0000-01-01",
    "-0001-01-01",
    "- 2020-01-02",
    "2020-01-02.",
    "1582-10-15",
    "1582-10-14",
    "1582-10-05",
    "1582-10-04",
    "1582-10-10",
    "1500-02-29",
    "1500-03-01",
    "1000-01-01",
    "0100-01-01",
    "0100-02-29",
    "0004-02-29",
    "-0004-02-29",
    "-0001-12-31",
    "-4712-01-01",
    "-32768-01-01",
    "-32767-01-01",
    "-20000-01-01",
    "-9999-01-01",
    "-10000-01-01",
    "32767-12-31",
    "32768-01-01",
    "99999-01-01",
    "1600-02-29",
    "2020-01-02T24:00:00",
    "2020-01-02T23:59:60",
    "2020-01-02T12:60:00",
    "2020-01-02T1:00:00",
    "2020-01-02T12:30:00.",
    "2020-01-02T12:30:00.123456789012",
    "2020-01-02\t",
    "\t2020-01-02",
    "2020-01-02\u{a0}",
    "\u{a0}2020-01-02",
    "2020-001-02",
    "02020-01-02",
    "2020-01-2",
    "2020-01-02T12:30:60",
    "2020-01-02T00:00:00",
    "2020-01-02T12:30:00 ",
    "2020-01-02  T12:30:00",
    "1582-10-15T12:00:00",
    "1000-01-01T12:00:00",
    "-0001-01-01T12:00:00",
    "0001-01-01T12:00:00",
    "2020-01-02T12:30:00.0",
    "2020-01-02T12:30:00,5",
    "-2020-1-1",
    "+2020-01-02",
    "2020-01-02T12:30:00.999999999",
    "2020-01-02T00:00:00.000000001",
    "-0002-03-01",
    "-0100-03-01",
    "0400-02-29",
    "0300-02-29",
    "1200-02-29",
    "1000-02-29",
    "1582-02-28",
    "1581-12-31",
];

/// Whole files: quotes, line breaks, rows of different lengths.
const TEXTS: &[(&str, &str)] = &[
    ("plain", "a,b,c\n1,2,3\n"),
    ("empty_fields", "a,,c\n,,\n"),
    ("trailing_separator", "a,b,\nc\n"),
    ("blank_lines", "\n\na\n"),
    ("crlf", "a\r\nb\r\n"),
    ("cr", "a\rb\r"),
    ("blank_crlf", "a\r\n\r\nb"),
    ("quoted_separator", "\"a,b\",c\n"),
    ("escaped_quote", "\"a\"\"b\",c\n"),
    ("quoted_newline", "\"a\nb\",c\nd\n"),
    ("text_after_quote", "\"a\"b,c\n"),
    ("quote_in_the_middle", "a\"b,c\n"),
    ("unterminated", "\"a,b\nc\n"),
    ("empty_quoted", "\"\",x\n"),
    ("empty_quoted_in_the_middle", "x,\"\",y\n"),
    ("space_before_quote", " \"a\" ,b\n"),
    (
        "quoted_numbers",
        "\"1\",\"007\",\" 1\",\"1.5\",\"2020-01-02\"\n",
    ),
    ("bom", "\u{feff}a,b\n"),
    ("double_bom", "\u{feff}\u{feff}a\n"),
    ("bom_and_quote", "\u{feff}\"a,b\",c\n"),
    ("semicolon", "a;b\n"),
    ("tab", "a\tb\n"),
    ("spaces", " a , 1 ,  b\n"),
    ("formulas", "=1+1,\"=2+2\", =3+3,=1+,=,\"=\"\n"),
    ("no_final_newline", "a,b\n1"),
    ("ragged", "a,b,c\n1\n1,2,3,4\n"),
    ("only_newline", "\n"),
    ("lone_quote", "\"\n"),
    ("quote_pair_then_text", "\"\"a\",b\n"),
    ("quote_then_space", "\"a\" ,b\n"),
    ("unterminated_then_closing_later", "\"a,b\nc\"d\ne\n"),
    ("unterminated_to_the_end", "\"a,b\nc,d\n"),
    ("doubled_quote_at_the_end", "\"a\"\""),
    ("triple_quote", "\"a\"\"\",b\n"),
    ("quote_inside_after_close", "\"a\"b\"c\",d\n"),
    ("second_field_quote_text", "x,\"b\"c\"\n"),
    ("quoted_then_separator_at_the_end", "\"a\",\n"),
    ("quoted_at_the_end", "\"a\""),
    ("quote_not_at_the_start", "x \"a\" y,z\n"),
    ("two_quoted_parts", "\"a\"  \"b\",c\n"),
    ("quoted_multiline_more_fields", "\"a\nb\",c,\"d\ne\"\nf,g\n"),
    ("tab_before_quote", "\t\"a\",b\n"),
    ("many_spaces_before_quote", "   \"a\",b\n"),
    ("space_then_text_after_close", "\"a\" b,c\n"),
    ("space_only_fields", "   ,\" \",x\n"),
    ("tab_only_field", "\t,x\n"),
    ("trailing_spaces_numbers", "1  ,  2,3\t\n"),
    ("quote_in_quoted_number", "\"1\"\"\",2\n"),
    ("cr_inside_quotes", "\"a\rb\",c\n"),
    ("crlf_inside_quotes", "\"a\r\nb\",c\n"),
    ("lf_cr_inside_quotes", "\"a\n\rb\",c\n"),
    ("lf_cr", "a\n\rb\n"),
    ("trailing_crlf_lf", "a\r\n\n"),
    ("only_spaces_line", "   \na\n"),
    ("many_columns", "a,b,c,d,e,f,g,h\n"),
    ("quote_after_separator_space", "a, \"b\"\n"),
    ("no_break_spaces", "a\u{a0}, \u{a0}\n"),
    ("blank_between_quoted", "\"a\"\n\n\"b\"\n"),
    ("quoted_empty_lines", "\"a\n\n\nb\"\n"),
];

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

fn text_files() -> Vec<(String, Vec<u8>, &'static str)> {
    TEXTS
        .iter()
        .map(|(name, content)| ((*name).to_owned(), content.as_bytes().to_vec(), "A1:F5"))
        .collect()
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn plain_numbers_text() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("fields", &Options::comma_separated(), &field_files(FIELDS))
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn iso_dates() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("dates", &Options::comma_separated(), &field_files(DATES))
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn quotes_line_breaks_rows() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("texts", &Options::comma_separated(), &text_files())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn quoted_fields_text() -> Result<(), Box<dyn StdError>> {
    let options = Options {
        quoted_fields: QuotedFields::Text,
        ..Options::comma_separated()
    };
    assert_reads_as_the_oracle("quoted_text", &options, &text_files())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn trimmed_spaces() -> Result<(), Box<dyn StdError>> {
    let options = Options {
        spaces: Spaces::Trimmed,
        ..Options::comma_separated()
    };
    let mut files = text_files();
    files.extend(field_files(FIELDS));
    assert_reads_as_the_oracle("trimmed", &options, &files)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn formula_fields() -> Result<(), Box<dyn StdError>> {
    let options = Options {
        formula_fields: FormulaFields::Evaluated,
        ..Options::comma_separated()
    };
    let mut files = text_files();
    files.extend(field_files(&[
        "=1+1",
        "=1+",
        "=",
        "=A1",
        "=SUM(1,2)",
        "= 1",
        " =1",
        "=\"a\"",
        "=1/0",
    ]));
    assert_reads_as_the_oracle("formulas", &options, &files)
}

/// The same files with another separator and delimiter written in place of the comma and the
/// double quote.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn separators_delimiters() -> Result<(), Box<dyn StdError>> {
    for (group, separator, delimiter) in [
        ("semicolon", ';', Some('"')),
        ("tab", '\t', Some('"')),
        ("pipe_and_apostrophe", '|', Some('\'')),
        ("no_delimiter", ',', None),
        ("space", ' ', Some('"')),
    ] {
        let options = Options {
            separator,
            delimiter,
            ..Options::comma_separated()
        };
        let files: Vec<_> = text_files()
            .into_iter()
            .map(|(name, content, range)| {
                let content = String::from_utf8_lossy(&content).into_owned();
                let mut written = content
                    .replace(',', "\u{1}")
                    .replace('"', &delimiter.unwrap_or('"').to_string());
                written = written
                    .replace(separator, "\u{2}")
                    .replace('\u{1}', &separator.to_string());
                (name, written.replace('\u{2}', ",").into_bytes(), range)
            })
            .collect();
        assert_reads_as_the_oracle(group, &options, &files)?;
    }
    Ok(())
}

/// Separators and delimiters that the text of the files itself uses: the same character for
/// both, a letter and a space.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn odd_separators_delimiters() -> Result<(), Box<dyn StdError>> {
    for (group, separator, delimiter, text) in [
        ("same_quote", '"', Some('"'), "a\"b\"\"c,d\n\"x\",y\n"),
        ("same_comma", ',', Some(','), "a,b,,c\n,x,y,\n"),
        ("letter_separator", 'a', Some('"'), "1a2a3\nbab\"cad\"\n"),
        ("letter_delimiter", ',', Some('b'), "1,b2,3b,4\nab,c\n"),
        ("space_delimiter", ',', Some(' '), "1, 2 ,3\n a ,b\n"),
        ("space_both", ' ', Some(' '), "1 2  3\n a b\n"),
    ] {
        let options = Options {
            separator,
            delimiter,
            ..Options::comma_separated()
        };
        let files = vec![(group.to_owned(), text.as_bytes().to_vec(), "A1:E3")];
        assert_reads_as_the_oracle(group, &options, &files)?;
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn non_utf8_bytes() -> Result<(), Box<dyn StdError>> {
    let files = vec![
        ("lone_byte".to_owned(), b"x\xff\xfey,a\n".to_vec(), "A1:C1"),
        (
            "bad_continuation".to_owned(),
            b"\xc3(,\xe2\x82\n".to_vec(),
            "A1:C1",
        ),
        (
            "truncated_sequence".to_owned(),
            b"ab\xf0\x9f".to_vec(),
            "A1:C1",
        ),
    ];
    assert_reads_as_the_oracle("bytes", &Options::comma_separated(), &files)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn sheet_edge() -> Result<(), Box<dyn StdError>> {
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
fn exported_text() -> Result<(), Box<dyn StdError>> {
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
fn exported_options() -> Result<(), Box<dyn StdError>> {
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

/// Fields that the detection of special numbers reads as numbers or as text, for the language
/// English (United States).
const SPECIAL: &[&str] = &[
    "2020-01-02",
    "1/2/2020",
    "1/2/20",
    "2020/01/02",
    "Jan 2 2020",
    "2 Jan 2020",
    "1-Jan-2020",
    "01.02.2020",
    "12:30",
    "12:30:45",
    "1:30 PM",
    "12:30:45.5",
    "25:00",
    "100%",
    "12.5%",
    "$1",
    "$1.00",
    "1,000",
    "1,000.5",
    "1.000,5",
    "1 000",
    "€1",
    "1 €",
    "-$1",
    "($1)",
    "(1)",
    "TRUE",
    "FALSE",
    "true",
    "True",
    "#N/A",
    "#DIV/0!",
    "1e5",
    "1E5",
    "0x10",
    "inf",
    "nan",
    "007",
    "1,5",
    "1.5.5",
    "12/31/2020",
    "13/1/2020",
    "31/12/2020",
    "2020-1-2",
    "20200102",
    "1/2",
    "5/3",
    "Jan",
    "1900-02-29",
    "1899-12-30",
    "0000-01-01",
    "-0004-01-01",
    "-5/6/2020",
    "1.5e3",
    "1 000,5",
    "+1",
    "-1",
    "+$1",
    "$-1",
    "1,0",
    ",5",
    "5,",
    "1,00,0",
    "12,345,678",
    "12,34",
    "1,2,3",
    " 1",
    "1 ",
    " 12:30",
    "10:5",
    "24:00",
    "0:00:00",
    "12:60",
    "2020-01-02T10:30:00",
    "2020-01-02 10:30:00",
    "1/1/1900",
    "12/30/1899",
    "2/29/1900",
    "3/1/1900",
    "12/31/9999",
    "1/1/10000",
    "1/1/00",
    "1/1/29",
    "1/1/30",
    "1/1/99",
    "AM",
    "12 AM",
    "12:00 AM",
    "12:00 PM",
    "13:00 PM",
    "00:00 AM",
    "Jan 5",
    "5 Jan",
    "January 5, 2020",
    "Monday",
    "Jan-20",
    "1-2",
    "1-2-3",
    "2-1-2020",
    "50%",
    "-50%",
    "%50",
    "5 %",
    "5%%",
    "1e2%",
    "$1e2",
    "1,5%",
    ".5%",
    "1.%",
    "(5)%",
    "€ 1",
    "EUR 1",
    "1EUR",
    "USD 1",
    "£1",
    "¥1",
    "100 $",
    "$ 100",
    "1.234,56 €",
    "€1,234.56",
    "1/1/01",
    "1/1/02",
    "1/1/03",
    "1/1/04",
    "1/1/05",
    "1/1/06",
    "1/1/07",
    "1/1/08",
    "1/1/09",
    "1/1/10",
    "1/1/11",
    "1/1/12",
    "1/1/13",
    "1/1/14",
    "1/1/15",
    "1/1/16",
    "1/1/17",
    "1/1/18",
    "1/1/19",
    "1/1/20",
    "1/1/21",
    "1/1/22",
    "1/1/23",
    "1/1/24",
    "1/1/25",
    "1/1/26",
    "1/1/27",
    "1/1/28",
    "1/1/31",
    "1/1/32",
    "1/1/33",
    "1/1/34",
    "1/1/35",
    "1/1/36",
    "1/1/37",
    "1/1/38",
    "1/1/39",
    "1/1/40",
    "1/1/41",
    "1/1/42",
    "1/1/43",
    "1/1/44",
    "1/1/45",
    "1/1/46",
    "1/1/47",
    "1/1/48",
    "1/1/49",
    "1/1/50",
    "1/1/51",
    "1/1/52",
    "1/1/53",
    "1/1/54",
    "1/1/55",
    "1/1/56",
    "1/1/57",
    "1/1/58",
    "1/1/59",
    "1/1/60",
    "1/1/61",
    "1/1/62",
    "1/1/63",
    "1/1/64",
    "1/1/65",
    "1/1/66",
    "1/1/67",
    "1/1/68",
    "1/1/69",
    "1/1/70",
    "1/1/71",
    "1/1/72",
    "1/1/73",
    "1/1/74",
    "1/1/75",
    "1/1/76",
    "1/1/77",
    "1/1/78",
    "1/1/79",
    "1/1/80",
    "1/1/81",
    "1/1/82",
    "1/1/83",
    "1/1/84",
    "1/1/85",
    "1/1/86",
    "1/1/87",
    "1/1/88",
    "1/1/89",
    "1/1/90",
    "1/1/91",
    "1/1/92",
    "1/1/93",
    "1/1/94",
    "1/1/95",
    "1/1/96",
    "1/1/97",
    "1/1/98",
    "1/1/1",
    "1/1/001",
    "1/1/0001",
    "1/1/100",
    "1/1/999",
    "1/1/1000",
    "1/1/20200",
    "1/1/1899",
    "1/1/0000",
    "01/01/2020",
    "1/32/2020",
    "2/30/2020",
    "0/1/2020",
    "1/0/2020",
    "1//2020",
    "1/2/3/4",
    "1/2/2020 10:30",
    "1/2/2020 10:30:45",
    "1/2/2020 1:30 PM",
    "2020-01-02 10:30",
    "10:30 1/2/2020",
    "1,000%",
    "1,000.5%",
    "$1,000",
    "$1,000.50",
    "1,000$",
    "$1,00",
    "$1.5.5",
    "$$1",
    "$1$",
    "$",
    "$.5",
    "$5.",
    "(1,000)",
    "( 1 )",
    "(1",
    "1)",
    "-(1)",
    "(-1)",
    "(+1)",
    "+(1)",
    "1,000,000",
    "1,000,00",
    "1000,000",
    "0,001",
    "0,000",
    "01,000",
    "1,000e3",
    "1e3,000",
    "12:30:45 PM",
    "12:30 pm",
    "12:30 Pm",
    "12:30PM",
    "12:30 P",
    "0:30 PM",
    "0 PM",
    "13 PM",
    "1 PM",
    "1pm",
    "12:30:45.123456",
    "12:30:45.",
    "12:30:45,5",
    "12.30",
    "12:3",
    "1:2:3",
    "1:2:3:4",
    "-12:30",
    "+12:30",
    "12:-30",
    "99:59:59",
    "1000:00",
    "100:00:00.5",
    "TRUE ",
    "  FALSE",
    "TRUEE",
    "T",
    "yes",
    "1.0",
    "0.0e0",
    "-0",
    "+0",
    "1_0",
    "١٢",
    "1E+5",
    "1e-5",
    "1.e5",
    ".e5",
    "1e5.5",
    "1d5",
    "1D5",
    "Infinity",
    "-inf",
    "+inf",
    "-nan",
    "NaN",
    "#VALUE!",
    "#NAME?",
    "Err:502",
    "1/2/3",
    "Jan 2020",
    "Jan 2, 2020",
    "Jan 2 20",
    "2 Jan",
    "Jan 32",
    "Jan 1 1899",
    "Mon Jan 2 2020",
    "1-Jan",
    "1-Jan-20",
    "1-Jan-1900",
    "01-Jan-2020",
    "1 Jan 2020",
    "Jan.2.2020",
    "1/Jan/2020",
    "2020-Jan-1",
    "2020-01",
    "2020-1",
    "2020",
    "1.2.2020",
    "1.2.20",
    "1.2",
    "2020.01.02",
    "2020-01-02Z",
    "2020-01-02+01:00",
    "2020-13-01",
    "2020-02-30",
    "2020-00-10",
    "20-01-02",
    "200-01-02",
    "10000-01-01",
    "-2020-01-01",
    "2020-01-02T",
    "2020-01-02T10:30",
    "2020-01-02T10:30:00.5",
    "2020-01-02T10:30:00Z",
    "2020-01-02 10:30:00 PM",
    "T10:30",
    "12/12/12",
    "1900/1/1",
    "1899-12-29",
    "1899-12-31",
    "0001-01-01",
    "9999-12-31",
    "99999-01-01",
];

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

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn special_numbers() -> Result<(), Box<dyn StdError>> {
    let year = current_year()?;
    let options = Options {
        separator: ';',
        special_numbers: SpecialNumbers::Detected,
        current_year: Some(year),
        ..Options::comma_separated()
    };
    assert_reads_as_the_oracle("special", &options, &field_files(SPECIAL))
}

/// The same text in each character set that the filter reads, as the bytes of the set.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn character_sets() -> Result<(), Box<dyn StdError>> {
    let text = "é€ñ;ab\n1;ü;\u{9f}\n";
    let latin1: Vec<u8> = text
        .chars()
        .filter_map(|character| u8::try_from(u32::from(character)).ok())
        .collect();
    let cp1252: Vec<u8> = vec![
        0xe9, 0x80, 0xf1, b';', b'a', b'b', b'\n', b'1', b';', 0xfc, b';', 0x81, 0x8d, 0x8f, 0x90,
        0x9d, 0x9f, 0xff, b'\n',
    ];
    let utf16 = |bom: &[u8], big: bool| {
        let mut bytes = bom.to_vec();
        for unit in text.encode_utf16() {
            bytes.extend(if big {
                unit.to_be_bytes()
            } else {
                unit.to_le_bytes()
            });
        }
        bytes
    };
    let utf8: Vec<u8> = text.as_bytes().to_vec();
    let mut utf8_bom = vec![0xef, 0xbb, 0xbf];
    utf8_bom.extend(&utf8);
    let cases: Vec<(Charset, &str, Vec<u8>)> = vec![
        (Charset::Utf8, "utf8", utf8.clone()),
        (Charset::Utf8, "utf8_bom", utf8_bom.clone()),
        (Charset::Utf8, "utf8_on_latin1", latin1.clone()),
        (Charset::Latin1, "latin1", latin1),
        (Charset::Latin1, "latin1_on_utf8", utf8.clone()),
        (Charset::Windows1252, "cp1252", cp1252.clone()),
        (Charset::Ascii, "ascii_on_cp1252", cp1252),
        (Charset::Windows1252, "cp1252_on_utf8", utf8.clone()),
        (Charset::Utf16, "utf16_le_bom", utf16(&[0xff, 0xfe], false)),
        (Charset::Utf16, "utf16_be_bom", utf16(&[0xfe, 0xff], true)),
        (Charset::Utf16, "utf16_le", utf16(&[], false)),
        (Charset::Utf16, "utf16_on_utf8_bom", utf8_bom),
    ];
    for (charset, name, bytes) in cases {
        let options = Options {
            separator: ';',
            charset,
            ..Options::comma_separated()
        };
        let files = vec![(format!("charset[{name}]"), bytes, "A1:C2")];
        assert_reads_as_the_oracle(&format!("charset_{name}"), &options, &files)?;
    }
    Ok(())
}

/// Every year from -1000 to -1, with its first day and the 29th of February, which the filter
/// reads as the dates of the Julian calendar, without a year 0.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn dates_before_year_one() -> Result<(), Box<dyn StdError>> {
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
fn special_numbers_by_language() -> Result<(), Box<dyn StdError>> {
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
