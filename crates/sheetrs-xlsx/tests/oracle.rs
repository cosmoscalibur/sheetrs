use std::collections::BTreeMap;
use std::error::Error as StdError;
use std::fmt::Write as _;
use std::fs::{self, File};

use sheetrs_core::{Cell, CellPos, ErrorKind, Formula, Value, Visibility};
use sheetrs_testkit::case::{Case, CellInput, CellValue, Format, Op, Read, SheetSpec};
use sheetrs_testkit::compare::{self, Leniency};
use sheetrs_testkit::crafted::{self, Package};
use sheetrs_testkit::oracle;

mod common;
use common::{
    REL_NS, package, package_of_one_sheet, rels_xml, single_sheet_package_with, workbook_xml,
    worksheet_xml,
};

const OUTPUT: &str = concat!(env!("CARGO_TARGET_TMPDIR"), "/oracle_read_back.xlsx");
const CRAFTED_DIR: &str = env!("CARGO_TARGET_TMPDIR");

/// Hand-written cells that real producers emit or that the format allows, as
/// (name, rows XML, shared strings XML).
const CRAFTED: &[(&str, &str, Option<&str>)] = &[
    (
        "empty_v_on_formula",
        r#"<row r="1"><c r="A1"><f>1+1</f><v></v></c></row>"#,
        None,
    ),
    (
        "inline_without_is",
        r#"<row r="1"><c r="A1" t="inlineStr"><v>abc</v></c></row>"#,
        None,
    ),
    (
        "bool_two",
        r#"<row r="1"><c r="A1" t="b"><v>2</v></c></row>"#,
        None,
    ),
    (
        "bool_word_true",
        r#"<row r="1"><c r="A1" t="b"><v>TRUE</v></c></row>"#,
        None,
    ),
    (
        "bool_word_false",
        r#"<row r="1"><c r="A1" t="b"><v>false</v></c></row>"#,
        None,
    ),
    (
        "escaped_carriage_return",
        r#"<row r="1"><c r="A1" t="s"><v>0</v></c></row>"#,
        Some("<si><t>a_x000D_b_x005F_x</t></si>"),
    ),
    (
        "str_without_v",
        r#"<row r="1"><c r="A1" t="str"><f>"x"</f></c></row>"#,
        None,
    ),
    (
        "padded_number",
        r#"<row r="1"><c r="A1"><v> 1 </v></c></row>"#,
        None,
    ),
    (
        "rich_inline",
        r#"<row r="1"><c r="A1" t="inlineStr"><is><r><t>a</t></r><r><t>b</t></r></is></c></row>"#,
        None,
    ),
    (
        "bool_caps_false",
        r#"<row r="1"><c r="A1" t="b"><v>FALSE</v></c></row>"#,
        None,
    ),
    (
        "bool_decimal_zero",
        r#"<row r="1"><c r="A1" t="b"><v>0.0</v></c></row>"#,
        None,
    ),
    (
        "number_with_exponent",
        r#"<row r="1"><c r="A1"><v>1.5E-3</v></c></row>"#,
        None,
    ),
    (
        "inline_with_escape",
        r#"<row r="1"><c r="A1" t="inlineStr"><is><t>x_x000A_y</t></is></c></row>"#,
        None,
    ),
    (
        "empty_v_shared",
        r#"<row r="1"><c r="A1" t="s"><v></v></c></row>"#,
        Some("<si><t>a</t></si>"),
    ),
    (
        "self_closing_v_shared",
        r#"<row r="1"><c r="A1" t="s"><v/></c></row>"#,
        Some("<si><t>a</t></si>"),
    ),
    (
        "empty_v_bool",
        r#"<row r="1"><c r="A1" t="b"><v></v></c></row>"#,
        None,
    ),
    (
        "empty_v_error",
        r#"<row r="1"><c r="A1" t="e"><v></v></c></row>"#,
        None,
    ),
    (
        "empty_v_str",
        r#"<row r="1"><c r="A1" t="str"><v></v></c></row>"#,
        None,
    ),
    (
        "inline_content_on_a_numeric_cell",
        r#"<row r="1"><c r="A1" t="n"><is><t>x</t></is></c></row>"#,
        None,
    ),
    (
        "empty_inline_string",
        r#"<row r="1"><c r="A1" t="inlineStr"><is></is></c></row>"#,
        None,
    ),
    (
        "empty_shared_string",
        r#"<row r="1"><c r="A1" t="s"><v>0</v></c></row>"#,
        Some("<si/>"),
    ),
    (
        "str_result_keeps_escapes",
        r#"<row r="1"><c r="A1" t="str"><v>x_x000D_y</v></c></row>"#,
        None,
    ),
    (
        "escaped_surrogate_pair",
        r#"<row r="1"><c r="A1" t="s"><v>0</v></c></row>"#,
        Some("<si><t>_xD83D__xDE00_</t></si>"),
    ),
];

struct Crafted {
    name: String,
    rows: String,
    range: &'static str,
    strings: Option<String>,
    properties: String,
}

const NUMBERS: &[&str] = &[
    "1_0",
    "1d5",
    "1e",
    "1 2",
    "1,5",
    "0x10",
    ".",
    "+",
    ".e1",
    "nan",
    "inf",
    "Infinity",
    "1e999",
    "-1e999",
    "1e-999",
    "  ",
    "+5",
    "-.5",
    "5.",
    "1E+2",
    "1e+",
    "0.5.5",
    "--1",
    "1-",
    "\u{661}\u{662}",
    "1\u{a0}",
    "\u{a0}1",
    "NaN",
    "-NaN",
    "Inf",
    "INF",
    "1e5x",
    "-",
    "-0",
    "0e0",
    "1e400",
    "123456789012345678901234567890",
    "0.1000000000000000055511151231257827",
    "NaNx",
    "INFx",
    "-INF",
    "+INF",
    "NAN",
    "nAn",
    " NaN",
    "Nan",
    "1.#INF",
    "1.#QNAN",
    "1.#IND",
    "-1.#INF",
    "INF1",
    "NaN1",
    "\tINF",
    "+NaN",
];
const BOOLEANS: &[&str] = &[
    "yes", "T", "t", "inf", "nan", "NaN", "1e999", "-1e999", " ", "True", " 1 ", "1abc", "abc1",
    "0abc", "+1", "-1", ".5", "0x1", "tRuE", "TRUE ", "false", "-0", "0e0", "Infinity", "INF",
    "-INF", "TRUE", "tRUE", "truE", "T R U E",
];
const INDEXES: &[&str] = &[
    "abc",
    " 0 ",
    "-1",
    "+0",
    "0x0",
    "1e0",
    "00",
    "99999999999",
    "1.0",
    "2147483647",
    "2147483648",
    "4294967296",
    "-0",
    "0 ",
];
const ERRORS: &[&str] = &[
    " ",
    "\t",
    "\n",
    "&#160;",
    "#FOO!",
    "#n/a",
    " #N/A ",
    "#SPILL!",
    "#CALC!",
    "#GETTING_DATA",
    "#NULL!",
    "#REF!",
    "#NUM!",
    "#VALUE!",
    "#DIV/0!",
    "#NAME?",
    "#N/A",
    "Err:502",
    "#FIELD!",
    "#NAME",
    "x",
    "#div/0!",
    " #DIV/0! ",
    "#Spill!",
    "#getting_data",
    "#N/A ",
    "#NULL!x",
    "#ref!",
];
const CELL_TYPES: &[&str] = &["x", "N", "S", "B", "STR", "inlinestr", "E", "D"];
const DATES: &[&str] = &[
    "2020-01-02",
    "2020-01-02T10:30:00",
    "2020-01-02T10:30:00.5",
    "2020-01-02T10:30:00Z",
    "10:30:00",
    "1900-01-01",
    "1900-02-28",
    "1900-03-01",
    "1899-12-31",
    "1904-01-01",
    "0001-01-01",
    "9999-12-31",
    "2020-1-2",
    "20200102",
    "abc",
    "2020-02-30",
    "2020-01-02T10:30",
    "2020-01-02+01:00",
    "2020-01-02T10:30:00.999",
    "2020-01-02T23:59:59.999",
    "2020-01-02T10:30:00+01:00",
    "2020-01-02T10:30:00-05:00",
    "2020-01-02T00:00:00+01:00",
    "2020-01-02Z",
    "2020-01-02z",
    "2020-01-02t10:30:00",
    "  2020-01-02",
    "2020-01-02 ",
    "+2020-01-02",
    "12020-01-02",
    "2020-01-02T24:00:00",
    "2020-01-02T10:60:00",
    "2020-01-02T10:30:60",
    "2020-01-02T24:30:00",
    "2020-01-02T25:00:00",
    "2019-02-29",
    "2020-02-29",
    "1900-02-29",
    "2020-13-01",
    "2020-00-10",
    " ",
    "2020-01-02T10:30:00+0100",
];
const DATES_1904: &[&str] = &[
    "2020-01-02",
    "1904-01-01",
    "1900-01-01",
    "2020-01-02T10:30:00",
    "2020-01-02T10:30:00+01:00",
    "2020-01-02+01:00",
    "2020-01-02Z",
];

const NUMBERS_MORE: &[&str] = &[
    "\n1", "&#13;1", " \n1", "\n\n-5", "\nNaN", "\nINF", "1.#NAN", "-1.#NAN", "1.#NANx", "1.#nan",
    "1.#NaN", "1.#SNAN", "\t 1",
];
const BOOLEANS_MORE: &[&str] = &["\n1", "&#13;1", "\t1"];
const INDEXES_MORE: &[&str] = &[
    "\u{2003}1",
    "\u{2000}-1",
    "\u{200B}1",
    "\u{200C}1",
    "\u{2028}1",
    "\u{a0}1",
    "-2147483648",
    "-2147483649",
    "\n1",
    "1",
    "&#8195;1",
];
const DATES_MORE: &[&str] = &[
    "-0002-03-01",
    "-0100-03-01",
    "1-01-01",
    "20-01-02",
    "99-01-01",
    "200-01-02",
    "-0001-01-01",
    "0000-01-01",
    "00000-01-01",
    "-0000-01-01",
    "32768-01-01",
    "32767-12-31",
    "65535-01-01",
    "99999-01-01",
    "100000-01-01",
    "9223372036854775807-01-01",
    "2020-01-02T12:00:00+00:30",
    "2020-01-02T12:00:00+05:30",
    "2020-01-02T12:00:00-05:30",
    "2020-01-02T12:00:00-00:30",
    "2020-01-02T12:00:00-00:15",
    "2020-01-02T12:00:00-00:01",
    "2020-01-02T12:00:00+14:00",
    "2020-01-02T12:00:00+14:01",
    "2020-01-02T12:00:00+15:00",
    "2020-01-02T12:00:00-14:00",
    "2020-01-02T12:00:00-14:30",
    "2020-01-02T12:00:00+00:60",
    "2020-01-02T12:00:00-00:00",
    "2020-01-02T10:30:00.",
    "2020-01-02T10:30:00.Z",
    "2020-01-02T10:30:00,5",
    "2020-01-02T10:30:00,5Z",
    "2020-01-02T10:30:00,5+01:00",
    "2020-01-02T10:30:00,",
    "2020-01-02T24:00:00.5",
    "2020-01-02T24:00:00.000000001",
    "2020-01-02T24:00:00.0",
    "2020-01-02T24:00:00.0000000001",
    "2020-01-02T24:00:00+01:00",
    "\u{2003}2020-01-02",
    "2020-01-02\u{2003}",
    "\u{a0}2020-01-02",
    "\u{3000}2020-01-02",
    "&#8195;2020-01-02",
    "2020-01-02&#10;",
];
const DATES_1904_MORE: &[&str] = &[
    "1904-01-01T10:30:00",
    "1903-12-31",
    "1904-01-02",
    "2020-01-02T12:00:00-05:30",
];
const DATE_1904_ATTRIBUTES: &[&str] = &[
    "1", "true", "on", "t", "2", "-1", "+1", "01", "1.0", "1e0", "1true", " 1", "1 ", "\t1", "1\t",
    "&#10;1", "1&#10;", "&#13;1", "1&#160;", "1&#8195;", "True", "TRUE", "T", "y", "yes", " true",
    "true ", " on", "on ", "0x1", "&#160;1", "&#8195;1", "0", "false", "",
];
const STRING_TEXTS: &[&str] = &[
    "a&#13;&#10;b",
    "a&#10;&#13;b",
    "a_x000D__x000A_b",
    "a&#13;_x000A_b",
    "a&#13;&#10;&#13;&#10;b",
    "a&#13;b",
    "a&#13;&#13;b",
    "a&#10;b",
    "a&#13;&#10;&#10;b",
    "_xD83D_",
    "_xDE00_",
    "a_xD83D_b",
    "_xDE00__xD83D_",
];
/// Cells with unusual structure, as (name, rows XML, range read back).
const STRUCTURES: &[(&str, &str, &str)] = &[
    (
        "inline_with_v_after_is",
        r#"<row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is><v>5</v></c></row>"#,
        "A1",
    ),
    (
        "inline_with_v_before_is",
        r#"<row r="1"><c r="A1" t="inlineStr"><v>5</v><is><t>b</t></is></c></row>"#,
        "A1",
    ),
    (
        "inline_with_self_closing_v",
        r#"<row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is><v/></c></row>"#,
        "A1",
    ),
    (
        "bad_cell_middle",
        r#"<row r="1"><c r="A1"><v>1</v></c><c r="XFE1"><v>2</v></c><c r="C1"><v>3</v></c></row><row r="2"><c r="A2"><v>4</v></c></row>"#,
        "A1:C3",
    ),
    (
        "bad_row_middle",
        r#"<row r="1"><c r="A1"><v>1</v></c></row><row r="1048577"><c r="A1"><v>2</v></c></row><row r="3"><c r="A3"><v>5</v></c></row>"#,
        "A1:C3",
    ),
    (
        "row_zero_middle",
        r#"<row r="1"><c r="A1"><v>1</v></c></row><row r="0"><c r="B1"><v>2</v></c></row><row r="3"><c r="A3"><v>5</v></c></row>"#,
        "A1:C3",
    ),
    (
        "reversed_middle",
        r#"<row r="1"><c r="A1"><v>1</v></c><c r="1A"><v>2</v></c><c r="C1"><v>3</v></c></row><row r="2"><c r="A2"><v>4</v></c></row>"#,
        "A1:C3",
    ),
    (
        "bad_row_text_addressed",
        r#"<row r="1"><c r="A1"><v>1</v></c></row><row r="x"><c r="B2"><v>2</v></c></row><row r="3"><c r="A3"><v>5</v></c></row>"#,
        "A1:C3",
    ),
    (
        "bad_row_then_unaddressed",
        r#"<row r="1"><c><v>1</v></c></row><row r="1048577"><c><v>2</v></c></row><row><c><v>3</v></c></row>"#,
        "A1:C4",
    ),
    (
        "row_zero_then_unaddressed",
        r#"<row r="2"><c><v>1</v></c></row><row r="0"><c><v>2</v></c></row><row><c><v>3</v></c></row>"#,
        "A1:C5",
    ),
    (
        "row_text_then_unaddressed",
        r#"<row r="1"><c><v>1</v></c></row><row r="x"><c><v>2</v></c></row><row><c><v>3</v></c></row>"#,
        "A1:C5",
    ),
    (
        "row_with_a_number_prefix",
        r#"<row r="3x"><c><v>1</v></c></row><row r="-1"><c><v>2</v></c></row><row><c><v>3</v></c></row>"#,
        "A1:C5",
    ),
    (
        "bad_cell_then_unaddressed",
        r#"<row r="1"><c r="A1"><v>1</v></c><c r="XFE1"><v>2</v></c><c><v>3</v></c><c><v>4</v></c></row>"#,
        "A1:E2",
    ),
    (
        "bad_cell_first",
        r#"<row r="1"><c r="1A"><v>2</v></c><c><v>3</v></c></row>"#,
        "A1:E2",
    ),
    (
        "empty_address_cell",
        r#"<row r="3"><c r=""><v>2</v></c><c><v>3</v></c></row>"#,
        "A1:E4",
    ),
    (
        "range_address_cell",
        r#"<row r="1"><c r="B1:C1"><v>2</v></c><c><v>3</v></c></row>"#,
        "A1:E2",
    ),
    (
        "sheet_address_cell",
        r#"<row r="2"><c r="Sheet1!B1"><v>2</v></c><c><v>3</v></c></row>"#,
        "A1:E3",
    ),
    (
        "row_zero_address_cell",
        r#"<row r="2"><c r="A0"><v>2</v></c><c><v>3</v></c></row>"#,
        "A1:E3",
    ),
    (
        "row_past_the_sheet_address_cell",
        r#"<row r="2"><c r="A1048577"><v>2</v></c><c><v>3</v></c></row>"#,
        "A1:E3",
    ),
    (
        "row_attribute_does_not_move_addressed_cells",
        r#"<row r="5"><c r="A1"><v>2</v></c><c><v>3</v></c></row>"#,
        "A1:E6",
    ),
    (
        "row_repeated",
        r#"<row r="1"><c><v>7</v></c><c><v>7</v></c></row><row r="1"><c><v>8</v></c></row>"#,
        "A1:E3",
    ),
    (
        "rows_out_of_order",
        r#"<row r="3"><c><v>3</v></c></row><row r="2"><c><v>2</v></c></row><row><c><v>9</v></c></row>"#,
        "A1:E5",
    ),
    (
        "row_with_a_wide_space",
        "<row r=\"\u{2003}3\"><c><v>1</v></c></row><row><c><v>2</v></c></row>",
        "A1:C5",
    ),
    (
        "duplicate_formula_then_value",
        r#"<row r="1"><c r="A1"><f>1+1</f><v>9</v></c><c r="A1"><v>5</v></c></row>"#,
        "A1",
    ),
    (
        "duplicate_formula_then_text_result",
        r#"<row r="1"><c r="A1"><f>1+1</f><v>9</v></c><c r="A1" t="str"><v>x</v></c></row>"#,
        "A1",
    ),
    (
        "duplicate_formula_then_inline",
        r#"<row r="1"><c r="A1"><f>1+1</f><v>9</v></c><c r="A1" t="inlineStr"><is><t>x</t></is></c></row>"#,
        "A1",
    ),
    (
        "duplicate_formula_then_empty_formula",
        r#"<row r="1"><c r="A1"><f>1+1</f><v>9</v></c><c r="A1"><f/><v>5</v></c></row>"#,
        "A1",
    ),
    (
        "duplicate_across_rows",
        r#"<row r="1"><c r="A1"><f>1+1</f><v>9</v></c></row><row r="1"><c r="A1"><v>5</v></c></row>"#,
        "A1",
    ),
    (
        "duplicate_value_then_formula",
        r#"<row r="1"><c r="A1"><v>5</v></c><c r="A1"><f>1+1</f><v>9</v></c></row>"#,
        "A1",
    ),
    (
        "duplicate_formula_over_formula",
        r#"<row r="1"><c r="A1"><f>1+1</f><v>9</v></c><c r="A1"><f>2+2</f><v>8</v></c></row>"#,
        "A1",
    ),
    (
        "lowercase_and_absolute_addresses",
        r#"<row r="1"><c r="a1"><v>1</v></c><c r="$B$1"><v>2</v></c></row>"#,
        "A1:C1",
    ),
    (
        "bool_then_constant",
        r#"<row r="1"><c r="A1" t="b"><v>1</v></c><c r="A1"><v>5</v></c></row>"#,
        "A1:A2",
    ),
    (
        "constant_then_bool",
        r#"<row r="1"><c r="A1"><v>5</v></c><c r="A1" t="b"><v>0</v></c></row>"#,
        "A1:A2",
    ),
    (
        "bool_then_formula",
        r#"<row r="1"><c r="A1" t="b"><v>1</v></c><c r="A1"><f>2+2</f><v>4</v></c></row>"#,
        "A1:A2",
    ),
    (
        "formula_then_bool",
        r#"<row r="1"><c r="A1"><f>2+2</f><v>4</v></c><c r="A1" t="b"><v>1</v></c></row>"#,
        "A1:A2",
    ),
    (
        "error_then_constant",
        r#"<row r="1"><c r="A1" t="e"><v>#N/A</v></c><c r="A1"><v>5</v></c></row>"#,
        "A1:A2",
    ),
    (
        "constant_then_error",
        r#"<row r="1"><c r="A1"><v>5</v></c><c r="A1" t="e"><v>#DIV/0!</v></c></row>"#,
        "A1:A2",
    ),
    (
        "empty_bool_over_constant",
        r#"<row r="1"><c r="A1"><v>5</v></c><c r="A1" t="b"><v></v></c></row>"#,
        "A1:A2",
    ),
    (
        "bool_over_shared_member",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">1+1</f></c></row><row r="2"><c r="A2" t="b"><v>1</v></c></row>"#,
        "A1:A3",
    ),
    (
        "bool_then_bool",
        r#"<row r="1"><c r="A1" t="b"><v>1</v></c><c r="A1" t="b"><v>0</v></c></row>"#,
        "A1:A2",
    ),
    (
        "error_then_error",
        r#"<row r="1"><c r="A1" t="e"><v>#N/A</v></c><c r="A1" t="e"><v>#DIV/0!</v></c></row>"#,
        "A1:A2",
    ),
    (
        "error_over_shared_member",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">1+1</f></c></row><row r="2"><c r="A2" t="e"><v>#N/A</v></c></row>"#,
        "A1:A3",
    ),
    (
        "bool_over_ignored_formula",
        r#"<row r="1"><c r="A1"><f t="bogus">1+1</f><v>5</v></c><c r="A1" t="b"><v>1</v></c></row>"#,
        "A1:A2",
    ),
    (
        "error_with_formula_text",
        r#"<row r="1"><c r="A1" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>"#,
        "A1:A2",
    ),
];

/// Array formulas with `ref` ranges in valid and invalid arrangements, as (name, rows XML, range).
const ARRAY_GROUPS: &[(&str, &str, &str)] = &[
    (
        "array_single",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1">1+1</f><v>7</v></c></row>"#,
        "A1:B2",
    ),
    (
        "array_block",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:B2">1+1</f><v>7</v></c></row>"#,
        "A1:C3",
    ),
    (
        "array_block_with_cached_cells",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A3">1+1</f><v>7</v></c></row><row r="2"><c r="A2"><v>5</v></c></row><row r="3"><c r="A3" t="str"><v>x</v></c></row>"#,
        "A1:A4",
    ),
    (
        "array_without_ref",
        r#"<row r="1"><c r="A1"><f t="array">1+1</f><v>7</v></c></row>"#,
        "A1:A2",
    ),
    (
        "array_invalid_ref",
        r#"<row r="1"><c r="A1"><f t="array" ref="zz">1+1</f><v>7</v></c></row>"#,
        "A1:A2",
    ),
    (
        "array_ref_not_top_left",
        r#"<row r="1"><c r="A1"><f t="array" ref="A2:A3">1+1</f><v>7</v></c></row>"#,
        "A1:A4",
    ),
    (
        "array_ref_anchor_inside",
        r#"<row r="2"><c r="A2"><f t="array" ref="A1:A3">1+1</f><v>7</v></c></row>"#,
        "A1:A4",
    ),
    (
        "array_empty_text",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A2"/><v>7</v></c></row>"#,
        "A1:A3",
    ),
    (
        "array_reversed_ref",
        r#"<row r="1"><c r="A1"><f t="array" ref="B2:A1">1+1</f><v>7</v></c></row>"#,
        "A1:C3",
    ),
    (
        "array_overlap_later_wins",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A3">1+1</f><v>7</v></c></row><row r="2"><c r="A2"><f t="array" ref="A2:A4">2+2</f><v>7</v></c></row>"#,
        "A1:A5",
    ),
    (
        "array_then_plain_inside",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A3">1+1</f><v>7</v></c></row><row r="2"><c r="A2"><f>3+3</f><v>6</v></c></row>"#,
        "A1:A4",
    ),
    (
        "plain_then_array_over",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A3">1+1</f><v>7</v></c></row><row r="2"><c r="A2"><v>6</v></c></row>"#,
        "A1:A4",
    ),
    (
        "array_over_shared",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A3">1+1</f><v>7</v></c></row><row r="2"><c r="A2"><f t="shared" ref="A2" si="0">4+4</f><v>6</v></c></row>"#,
        "A1:A4",
    ),
    (
        "array_in_later_row_covers_earlier",
        r#"<row r="3"><c r="A3"><f t="array" ref="A3:A5">1+1</f><v>7</v></c></row><row r="4"><c r="A4"><v>1</v></c></row>"#,
        "A1:A6",
    ),
    (
        "array_wide_column_range",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:C1">1+1</f><v>7</v></c></row>"#,
        "A1:D2",
    ),
    (
        "constant_before_array",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A3">1+1</f><v>7</v></c></row><row r="4"><c r="A4"><v>5</v></c></row>"#,
        "A1:A4",
    ),
    (
        "constant_before_array_in_range",
        r#"<row r="2"><c r="A2"><v>5</v></c></row><row r="3"><c r="A3"><f t="array" ref="A3:A4">1+1</f><v>7</v></c></row>"#,
        "A1:A5",
    ),
    (
        "formula_before_array_in_range",
        r#"<row r="1"><c r="A1"><f>9+9</f><v>18</v></c></row><row r="2"><c r="A2"><f t="array" ref="A2:A3">1+1</f><v>7</v></c></row>"#,
        "A1:A4",
    ),
    (
        "array_whole_column",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A1048576">1+1</f><v>7</v></c></row>"#,
        "A1:A3",
    ),
    (
        "array_past_sheet",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A1048577">1+1</f><v>7</v></c></row>"#,
        "A1:A3",
    ),
    (
        "array_past_row_two_columns",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:B1048577">1+1</f><v>7</v></c></row>"#,
        "A1:B3",
    ),
    (
        "array_past_row_far",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A2000000">1+1</f><v>7</v></c></row>"#,
        "A1:A3",
    ),
    (
        "array_past_row_u32",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A4294967296">1+1</f><v>7</v></c></row>"#,
        "A1:A3",
    ),
    (
        "dropped_array_over_constant",
        r#"<row r="1"><c r="A1"><v>3</v></c><c r="A1"><f t="array">1+1</f><v>7</v></c></row>"#,
        "A1:A2",
    ),
    (
        "dropped_array_over_formula",
        r#"<row r="1"><c r="A1"><f>4+4</f><v>8</v></c><c r="A1"><f t="array">1+1</f><v>7</v></c></row>"#,
        "A1:A2",
    ),
    (
        "array_over_constant_same_address",
        r#"<row r="1"><c r="A1"><v>3</v></c><c r="A1"><f t="array" ref="A1:A2">1+1</f><v>7</v></c></row>"#,
        "A1:A3",
    ),
    (
        "constant_over_array_same_address",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A2">1+1</f><v>7</v></c><c r="A1"><v>3</v></c></row>"#,
        "A1:A3",
    ),
    (
        "array_dependent_text",
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A2">1+1</f><v>7</v></c><c r="B1" t="str"><v>x</v></c></row>"#,
        "A1:B3",
    ),
    (
        "shared_anchor_then_array_over",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">1+1</f><v>2</v></c><c r="A1"><f t="array" ref="A1:A2">5+5</f><v>7</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c></row><row r="3"><c r="A3"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A4",
    ),
];

/// Shared formula groups with anchors and dependents in valid and invalid arrangements, as
/// (name, rows XML, range).
const SHARED_GROUPS: &[(&str, &str, &str)] = &[
    (
        "shared_valid",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c></row><row r="3"><c r="A3"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A4",
    ),
    (
        "shared_anchor_without_ref",
        r#"<row r="1"><c r="A1"><f t="shared" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_ref_not_containing_anchor",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A2:A3" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_dependent_without_anchor",
        r#"<row r="1"><c r="A1"><f t="shared" si="0"/><v>9</v></c></row><row r="2"><c r="A2"><v>3</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_dependent_outside_ref",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c></row><row r="4"><c r="A4"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A5",
    ),
    (
        "shared_dependent_before_anchor",
        r#"<row r="1"><c r="A1"><f t="shared" si="0"/><v>9</v></c></row><row r="2"><c r="A2"><f t="shared" ref="A1:A3" si="0">1+1</f><v>2</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_two_anchors",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" ref="A2:A3" si="0">2+2</f><v>4</v></c></row><row r="3"><c r="A3"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A4",
    ),
    (
        "shared_anchor_empty_text",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0"/><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_dependent_with_text",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0">5+5</f><v>9</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_ref_invalid",
        r#"<row r="1"><c r="A1"><f t="shared" ref="zz" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_ref_reversed",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A3:A1" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_two_dimensional",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:B2" si="0">1+1</f><v>2</v></c><c r="B1"><f t="shared" si="0"/><v>9</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c><c r="B2"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:C3",
    ),
    (
        "shared_dependent_without_value",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_invalid_then_valid_anchor",
        r#"<row r="1"><c r="A1"><f t="shared" ref="zz" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" ref="A2:A3" si="0">2+2</f><v>4</v></c></row><row r="3"><c r="A3"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A4",
    ),
    (
        "shared_valid_then_invalid_anchor",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" ref="zz" si="0">2+2</f><v>4</v></c></row><row r="3"><c r="A3"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A4",
    ),
    (
        "shared_other_group_survives",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">1+1</f><v>2</v></c><c r="B1"><f t="shared" si="1"/><v>9</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:B2",
    ),
    (
        "shared_invalid_anchor_replaced_by_plain_formula",
        r#"<row r="1"><c r="A1"><f t="shared" ref="zz" si="0">1+1</f><v>2</v></c><c r="A1"><f>3</f><v>3</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_valid_anchor_replaced_by_plain_formula",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">1+1</f><v>2</v></c><c r="A1"><f>3</f><v>3</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_valid_anchor_replaced_by_constant",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">1+1</f><v>2</v></c><c r="A1"><v>3</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_invalid_dependent_replaced_by_plain_formula",
        r#"<row r="1"><c r="A1"><f t="shared" ref="zz" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c><c r="A2"><f>4</f><v>4</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_invalid_dependent_replaced_by_constant",
        r#"<row r="1"><c r="A1"><f t="shared" ref="zz" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c><c r="A2"><v>4</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_groups_swapped_at_same_address",
        r#"<row r="1"><c r="A1"><f t="shared" ref="zz" si="0">1+1</f><v>2</v></c><c r="A1"><f t="shared" ref="A1:A2" si="1">5+5</f><v>5</v></c></row><row r="2"><c r="A2"><f t="shared" si="1"/><v>9</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_valid_dependent_then_constant",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c><c r="A2"><v>4</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_valid_constant_then_dependent",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><v>4</v></c><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_invalid_constant_then_dependent",
        r#"<row r="1"><c r="A1"><f t="shared" ref="zz" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><v>4</v></c><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_valid_plain_then_dependent",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f>4</f><v>4</v></c><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_invalid_plain_then_dependent",
        r#"<row r="1"><c r="A1"><f t="shared" ref="zz" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f>4</f><v>4</v></c><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_invalid_dependent_then_text_dependent",
        r#"<row r="1"><c r="A1"><f t="shared" ref="zz" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c><c r="A2"><f t="shared" si="0">7+7</f><v>7</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_valid_dependent_then_constant_text",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c><c r="A2" t="str"><v>x</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_valid_anchor_then_invalid_anchor_same_cell",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">1+1</f><v>2</v></c><c r="A1"><f t="shared" ref="zz" si="1">5+5</f><v>5</v></c></row><row r="2"></row>"#,
        "A1:A3",
    ),
    (
        "shared_invalid_dependent_over_valid_dependent",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c><c r="A2"><f t="shared" si="1"/><v>8</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_orphan_dependent_over_valid_dependent",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c><c r="A2"><f t="shared" si="2"/><v>7</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_valid_dependent_over_orphan_dependent",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="2"/><v>7</v></c><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A3",
    ),
    (
        "shared_invalid_anchor_over_valid_anchor_then_constant",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">1+1</f><v>2</v></c><c r="A1"><f t="shared" ref="zz" si="1">5+5</f><v>5</v></c><c r="A1"><v>3</v></c></row><row r="2"></row>"#,
        "A1:A3",
    ),
    (
        "shared_two_invalid_then_constant",
        r#"<row r="1"><c r="A1"><f t="shared" ref="zz" si="1">5+5</f><v>5</v></c><c r="A1"><f t="shared" ref="zz" si="3">1</f><v>1</v></c><c r="A1"><v>3</v></c></row><row r="2"></row>"#,
        "A1:A3",
    ),
    (
        "shared_cell_in_range_without_formula",
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><v>7</v></c></row><row r="3"><c r="A3"><f t="shared" si="0"/><v>9</v></c></row>"#,
        "A1:A3",
    ),
];

/// Adds one package per value, each with the value as the content of cell `A1`.
fn add_matrix(
    entries: &mut Vec<Crafted>,
    kind: &str,
    attributes: &str,
    strings: Option<&str>,
    properties: &str,
    values: &[&str],
) {
    for value in values {
        entries.push(Crafted {
            name: format!("{kind}[{value}]"),
            rows: format!(r#"<row r="1"><c r="A1"{attributes}><v>{value}</v></c></row>"#),
            strings: strings.map(str::to_owned),
            range: "A1",
            properties: properties.to_owned(),
        });
    }
}

/// The `ref` attribute of a shared formula anchor spelled in many ways. The whole sheet,
/// `A1:XFD1048576`, is absent: `LibreOffice` runs out of memory materialising it, so the oracle
/// has no answer; the reader's refusal is covered in `tests/read.rs`.
const SHARED_REFERENCES: &[&str] = &[
    "A1:A",
    "A1:1",
    "A1:$A",
    "A1:A$",
    "A1:$",
    "A1:0",
    "A1:-1",
    "A1:+1",
    "A1:+A1",
    "A1:!",
    "A1:A1048577x",
    "A1:$A$0",
    "A1:A$0",
    "A1:A0$",
    "A1:B",
    "A1:B0z",
    "A1:XFD0",
    "A1:XFE",
    "A1:XFE0",
    "A1:AAAA0",
    "A1:A0:A2",
    "A2:A0",
    "A$1:A0",
    "A1:a0",
    "A1:A+1x",
    "A1:A-x",
    "A1:A0",
    "A1:A00",
    "A+0:A1",
    "A-0:A1",
    "A+1:A0",
    "A-1:A1",
    "A1:A+0x2",
    "A1:A-0x2",
    "A1:A0x0",
    "A0x1:A2",
    "A0x2:A3",
    "A1:A0X2",
    "A1:A0x",
    "A1:A0xg",
    "A1:A+",
    "A1:A-",
    "A1:A+-1",
    "A1:A1+1",
    "A1:A 2",
    "A1:A1 2",
    "A1:A0b1",
    "A1:A0o7",
    "A1:A1_0",
    "A1:A2",
    "A1",
    "$A$1:$A$2",
    "a1:a2",
    "A1:",
    ":A2",
    "",
    "A1:A2:A3",
    "A1:A2 B1",
    " A1:A2",
    "A1:A2 ",
    "A1:A2000000",
    "A1:XFE2",
    "A0:A2",
    "A2:A3",
    "A1:B1",
    "1:2",
    "A:A",
    "R1C1:R2C1",
    "Sheet1!A1:A2",
    "A1:A2,B1",
    "A1:A2\t",
    "A1 :A2",
    "A1: A2",
    "&#10;A1:A2",
    "A1:A99999999999999999999",
    "A1:A1048577",
    "A1048577:A1048578",
    "A:XFE",
    "A:A1",
    "1:A2",
    "AAAA1:A2",
    "A1:A-1",
    "A1:A+2",
    "A1:A2x",
    "$A1:A$2",
    "A$1:$A2",
    "A1:$A$2",
    "$$A1:A2",
    "0:2",
    "XFD1:XFD2",
    "A1:A2;",
    "A1;A2",
    "A1:a$2",
    "A1:A2&#10;",
    "A1:A2&#13;",
    "A1:A2&#9;",
    "A1:A2&#32;",
    "A01:A2",
    "A1:A02",
    "1:02",
    "A1:XFD1",
    "A1:A18446744073709551616",
    "A1:A4294967297",
    "A1:A2  ",
    "A1:AAA1",
    "a:a",
    "$A:$A",
    "$1:$2",
    "A1:A2&#160;",
    "A1 ",
    "A1:A2\n",
    "A+1:A2",
    "A-1:A2",
    "A+1",
    "A-1",
    "+A1:A2",
    "A1:+A2",
    "A+1:A+2",
    "A+0:A1",
    "A1:A2.5",
    "A1:A2e0",
    "A1:A0x2",
    "A1:A+0",
    "A1:A+1",
    "A1:A+3",
    "A1:A+4",
    "A1:A+5",
    "A1:A+6",
    "A1:A+7",
    "A1:A-0",
    "A1:A-2",
    "A1:A-3",
    "A1:A-4",
    "A1:A-5",
    "A1:A-6",
    "A1:A-7",
    "A1:A+22",
    "A1:B+2",
    "A1:A-22",
    "A1:A+2 ",
    "A1:A+002",
    "A1:A+4294967297",
    "A1:A-4294967295",
];

/// Shared formula anchors with the `ref` attribute spelled in many ways.
fn shared_reference_entries(entries: &mut Vec<Crafted>) {
    for reference in SHARED_REFERENCES {
        entries.push(Crafted {
            name: format!("shared_ref[{reference}]"),
            rows: format!(
                r#"<row r="1"><c r="A1"><f t="shared" ref="{reference}" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#
            ),
            strings: None,
            range: "A1:A3",
            properties: String::new(),
        });
    }
}

/// Array formula anchors with the `ref` attribute spelled in many ways.
fn array_reference_entries(entries: &mut Vec<Crafted>) {
    for reference in SHARED_REFERENCES {
        entries.push(Crafted {
            name: format!("array_ref[{reference}]"),
            rows: format!(
                r#"<row r="1"><c r="A1"><f t="array" ref="{reference}">1+1</f><v>2</v></c></row>"#
            ),
            strings: None,
            range: "A1:B3",
            properties: String::new(),
        });
    }
}

fn entry(name: String, rows: String, range: &'static str) -> Crafted {
    Crafted {
        name,
        rows,
        strings: None,
        range,
        properties: String::new(),
    }
}

/// Typed cell values: numbers, booleans, shared string indexes, errors, dates, inline and
/// string results, and unknown cell types.
fn value_entries() -> Vec<Crafted> {
    let mut entries: Vec<Crafted> = CRAFTED
        .iter()
        .map(|(name, rows, strings)| Crafted {
            name: (*name).to_owned(),
            rows: (*rows).to_owned(),
            strings: strings.map(str::to_owned),
            range: "A1",
            properties: String::new(),
        })
        .collect();
    let indexed = Some("<si><t>a</t></si>");
    let indexed_more = Some("<si><t>a</t></si><si><t>b</t></si>");
    add_matrix(&mut entries, "number", "", None, "", NUMBERS);
    add_matrix(&mut entries, "number", "", None, "", NUMBERS_MORE);
    add_matrix(&mut entries, "boolean", r#" t="b""#, None, "", BOOLEANS);
    add_matrix(
        &mut entries,
        "boolean",
        r#" t="b""#,
        None,
        "",
        BOOLEANS_MORE,
    );
    add_matrix(&mut entries, "index", r#" t="s""#, indexed, "", INDEXES);
    add_matrix(
        &mut entries,
        "index",
        r#" t="s""#,
        indexed_more,
        "",
        INDEXES_MORE,
    );
    add_matrix(&mut entries, "error", r#" t="e""#, None, "", ERRORS);
    add_matrix(&mut entries, "date", r#" t="d""#, None, "", DATES);
    add_matrix(&mut entries, "date", r#" t="d""#, None, "", DATES_MORE);
    for text in STRING_TEXTS {
        entries.push(Crafted {
            strings: Some(format!("<si><t>{text}</t></si>")),
            ..entry(
                format!("shared[{text}]"),
                r#"<row r="1"><c r="A1" t="s"><v>0</v></c></row>"#.to_owned(),
                "A1",
            )
        });
        entries.push(entry(
            format!("inline[{text}]"),
            format!(r#"<row r="1"><c r="A1" t="inlineStr"><is><t>{text}</t></is></c></row>"#),
            "A1",
        ));
        entries.push(entry(
            format!("result[{text}]"),
            format!(r#"<row r="1"><c r="A1" t="str"><v>{text}</v></c></row>"#),
            "A1",
        ));
    }
    for cell_type in CELL_TYPES {
        add_matrix(
            &mut entries,
            "type",
            &format!(r#" t="{cell_type}""#),
            None,
            "",
            &["1"],
        );
    }
    entries
}

/// Date cells under the 1900 and 1904 date systems, and the spellings of the flag.
fn date_system_entries() -> Vec<Crafted> {
    let mut entries = Vec::new();
    let flag = r#"<workbookPr date1904="1"/>"#;
    add_matrix(
        &mut entries,
        "date1904",
        r#" t="d""#,
        None,
        flag,
        DATES_1904,
    );
    add_matrix(
        &mut entries,
        "date1904",
        r#" t="d""#,
        None,
        flag,
        DATES_1904_MORE,
    );
    for attribute in DATE_1904_ATTRIBUTES {
        let properties = format!(r#"<workbookPr date1904="{attribute}"/>"#);
        add_matrix(
            &mut entries,
            "date1904_attribute",
            r#" t="d""#,
            None,
            &properties,
            &["1904-01-01"],
        );
    }
    for (name, properties) in [
        (
            "date1904_twice",
            r#"<workbookPr date1904="1"/><workbookPr date1904="0"/>"#,
        ),
        (
            "date1904_twice_reversed",
            r#"<workbookPr date1904="0"/><workbookPr date1904="1"/>"#,
        ),
    ] {
        add_matrix(
            &mut entries,
            name,
            r#" t="d""#,
            None,
            properties,
            &["1904-01-01"],
        );
    }
    entries
}

/// Cell addresses, rows, duplicates and inline-string structure.
fn layout_entries() -> Vec<Crafted> {
    STRUCTURES
        .iter()
        .map(|(name, rows, range)| entry((*name).to_owned(), (*rows).to_owned(), range))
        .collect()
}

/// Formula types and shared formula groups with their `ref` spellings.
fn shared_formula_entries() -> Vec<Crafted> {
    let mut entries = Vec::new();
    for si in ["x", "", "0", "0.0", "1e0", "-1", " 0", "4294967296"] {
        entries.push(entry(
            format!("shared_si[{si}]"),
            format!(
                r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="{si}">1+1</f><v>5</v></c></row><row r="2"><c r="A2"><f t="shared" si="{si}"/><v>6</v></c></row>"#
            ),
            "A1:A3",
        ));
    }
    shared_reference_entries(&mut entries);
    for kind in ["", "bogus", "Shared", " normal", "NORMAL", "normal"] {
        entries.push(entry(
            format!("formula_type[{kind}]"),
            format!(r#"<row r="1"><c r="A1"><f t="{kind}">1+1</f><v>5</v></c></row>"#),
            "A1",
        ));
    }
    entries.extend(
        SHARED_GROUPS
            .iter()
            .map(|(name, rows, range)| entry((*name).to_owned(), (*rows).to_owned(), range)),
    );
    entries
}

/// Functions, as an XLSX file writes them, that `LibreOffice` may recalculate on load although
/// the cell caches a number; each is written with a number cached that its result is not.
const FUNCTIONS: &[&str] = &[
    "NOW()",
    "TODAY()",
    "RAND()",
    "RANDBETWEEN(1,2)",
    "_xlfn.RANDARRAY()",
    "OFFSET(B1,0,0)",
    "INDIRECT(\"B1\")",
    "INFO(\"system\")",
    "CELL(\"row\")",
    "CELL(\"filename\")",
    "CELL(\"contents\",B1)",
    "HYPERLINK(\"x\",\"y\")",
    "_xlfn.FILTERXML(\"<a/>\",\"/a\")",
    "_xlfn.FORMULATEXT(B1)",
    "ROW()",
    "COLUMN()",
    "SUM(B1)",
    "_xlfn.WEBSERVICE(\"x\")",
    "IF(1,1,2)",
    "ISFORMULA(B1)",
    "now()",
    "Now()",
    "NOW ()",
    "NOW( )",
    "_xlfn.NOW()",
    "1+NOW()",
    "IF(1,NOW(),2)",
    "\"NOW()\"",
    "SUM(NOW())",
    "NOW",
    "'NOW'()",
    "NOW(),1",
    "_xlfn._xlws.FILTER(B1:B2,B1:B2)",
    "_xlfn.RANDARRAY(1)",
    "rand()",
    "OFFSET (B1,0,0)",
    "Sheet1!NOW()",
    "INDIRECT (\"B1\")",
    "TODAY()+0",
    "(NOW())",
    "-NOW()",
    "NOW()*0",
    "CELL (\"row\")",
    "_xlfn.FORMULATEXT (B1)",
    "AINFO()",
    "NOWADAYS()",
    "XNOW()",
    "MYNOW()",
];

/// Cells that cache a number the function does not give.
fn function_entries() -> Vec<Crafted> {
    FUNCTIONS
        .iter()
        .map(|function| {
            entry(
                format!("function[{function}]"),
                format!(r#"<row r="1"><c r="A1"><f>{function}</f><v>999</v></c></row>"#),
                "A1:A1",
            )
        })
        .collect()
}

/// Array formulas with their `ref` spellings and their overlaps with other cells.
fn array_formula_entries() -> Vec<Crafted> {
    let mut entries = Vec::new();
    array_reference_entries(&mut entries);
    entries.extend(
        ARRAY_GROUPS
            .iter()
            .map(|(name, rows, range)| entry((*name).to_owned(), (*rows).to_owned(), range)),
    );
    entries
}

/// Reads each hand-written package with the reader and with the oracle and reports every
/// cell where they differ.
fn assert_reads_as_the_oracle(
    group: &str,
    entries: &[Crafted],
    implied_values: bool,
) -> Result<(), Box<dyn StdError>> {
    let mut packages = Vec::new();
    for entry in entries {
        packages.push(Package {
            name: entry.name.clone(),
            bytes: single_sheet_package_with(
                &entry.rows,
                entry.strings.as_deref(),
                &entry.properties,
            )?
            .into_inner(),
            sheet: "S1".to_owned(),
            range: entry.range.to_owned(),
        });
    }
    crafted::assert_reads_as_the_oracle(
        CRAFTED_DIR,
        group,
        "xlsx",
        None,
        &packages,
        |path| Ok(sheetrs_xlsx::read(File::open(path)?)?),
        move |expected, actual| leniency(expected, actual, implied_values),
    )
}

/// The names of the formulas that `LibreOffice` makes of boolean and error cells.
const IMPLIED: [&str; 9] = [
    "=TRUE()", "=FALSE()", "=#N/A", "=#DIV/0!", "=#VALUE!", "=#NUM!", "=#NULL!", "=#NAME?",
    "=#SPILL!",
];

/// `LibreOffice` compiles the text of an error cell as a formula, and the reader gives the cell
/// that formula: the one of the names above is the name, and the text of any other is the text.
fn leniency(expected: &CellValue, actual: Option<&Cell>, implied_values: bool) -> Leniency {
    let known = compare::formula_of(expected).is_some_and(|text| IMPLIED.contains(&text.as_str()));
    if known {
        let text = actual.and_then(|cell| match &cell.formula {
            Some(Formula::Text(text)) => Some(text.as_str()),
            _ => None,
        });
        if text.map(|text| format!("={text}")) != compare::formula_of(expected).cloned() {
            return Leniency::Mismatch;
        }
        // The values are those of the oracle only where no other cell shares the address.
        return if implied_values {
            Leniency::Values
        } else {
            Leniency::Strict
        };
    }
    Leniency::Strict
}

/// Typed cell values of hand-written parts read as the oracle gives them.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn typed_cell_values() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("value", &value_entries(), true)
}

/// Date cells and the 1904 flag read as the oracle gives them.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn date_cells_follow_date_system_flag() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("date_system", &date_system_entries(), false)
}

/// Addresses, rows and repeated cells resolve as the oracle resolves them.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn cell_addresses_rows_duplicates() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("layout", &layout_entries(), false)
}

/// Formula types and shared groups load as the oracle loads them.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn formula_types_shared_groups() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("shared_formula", &shared_formula_entries(), false)
}

/// Array formulas load as the oracle loads them.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn stale_number_functions() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("functions", &function_entries(), false)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn array_formulas_fill_area() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("array_formula", &array_formula_entries(), false)
}

fn spec(name: &str, cells: &[(&str, CellInput)]) -> SheetSpec {
    SheetSpec {
        name: name.to_owned(),
        cells: cells
            .iter()
            .map(|(address, content)| ((*address).to_owned(), content.clone()))
            .collect::<BTreeMap<_, _>>(),
    }
}

fn formula(text: &str) -> CellInput {
    CellInput::Text(text.to_owned())
}

/// The reader returns the values `LibreOffice` loads from an XLSX file it saved.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn saved_workbook_reads_back() -> Result<(), Box<dyn StdError>> {
    let case = Case {
        name: "xlsx_read_back".to_owned(),
        sheets: vec![
            spec(
                "S1",
                &[
                    ("A1", CellInput::Number(1.0)),
                    ("A2", CellInput::Number(2.5)),
                    ("A3", CellInput::Text("text & more".to_owned())),
                    ("B1", formula("=SUM(A1:A2)")),
                    ("B2", formula("=1/0")),
                    ("B3", formula("=\"!\"&A3")),
                    ("C1", formula("=0.1+0.2")),
                    ("C2", CellInput::Number(6.934_698_245_112_694e276)),
                ],
            ),
            spec("S2", &[("A1", CellInput::Text("x".to_owned()))]),
        ],
        // Reading the saved file back through the oracle gives the values LibreOffice
        // loads from it, which is what the reader must reproduce.
        ops: vec![
            Op::SaveAs {
                format: Format::Xlsx,
                path: OUTPUT.to_owned(),
                filter_options: None,
            },
            Op::Open {
                path: OUTPUT.to_owned(),
                filter: None,
            },
        ],
        reads: vec![
            Read {
                sheet: "S1".to_owned(),
                range: "A1:C3".to_owned(),
            },
            Read {
                sheet: "S2".to_owned(),
                range: "A1".to_owned(),
            },
        ],
    };
    let mut observed = oracle::run(&[case])?.into_observed()?;
    let observed = observed.remove(0);

    let workbook = sheetrs_xlsx::read(File::open(OUTPUT)?)?;
    let names: Vec<&str> = workbook.sheets().map(|sheet| sheet.name()).collect();
    assert_eq!(names, vec!["S1", "S2"]);
    assert!(
        workbook
            .sheets()
            .all(|sheet| sheet.visibility() == Visibility::Visible)
    );

    // LibreOffice stores formula results in XLSX with 15 significant digits, so
    // 0.1+0.2 reads back as 0.3 although it is 0.30000000000000004 in memory.
    let stored = workbook
        .sheet("S1")
        .and_then(|sheet| sheet.get(CellPos { row: 0, col: 2 }))
        .map(|cell| cell.to_cell().value);
    assert_eq!(stored, Some(Value::Number(0.3)));

    for read in &observed.reads {
        let sheet = workbook
            .sheet(&read.sheet)
            .ok_or_else(|| format!("sheet {} is missing", read.sheet))?;
        for (row, cells) in (0..).zip(&read.cells) {
            for (col, expected) in (0..).zip(cells) {
                let actual = sheet.get(CellPos { row, col }).map(|view| view.to_cell());
                assert!(
                    compare::matches(expected, actual.as_ref(), false, false),
                    "{}!{row},{col}: oracle {expected:?}, read {actual:?}",
                    read.sheet
                );
            }
        }
    }
    Ok(())
}

/// What `LibreOffice` keeps of the cached result of a formula whose cache disagrees with it,
/// as (name, cell XML, number the oracle shows, stale flag of the cell the reader returns).
const FORMULA_CACHES: &[(&str, &str, Option<f64>, Option<bool>)] = &[
    (
        "plain_number",
        "<c><f>1+1</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "plain_number_one",
        "<c><f>1+1</f><v>1</v></c>",
        Some(1.0),
        Some(false),
    ),
    (
        "zero_number",
        "<c><f>1+1</f><v>0</v></c>",
        Some(2.0),
        Some(true),
    ),
    (
        "text_number",
        "<c><f>1+1</f><v>abc</v></c>",
        Some(2.0),
        Some(true),
    ),
    ("no_cache", "<c><f>1+1</f></c>", Some(2.0), Some(true)),
    (
        "string",
        r#"<c t="str"><f>1+1</f><v>1</v></c>"#,
        Some(2.0),
        Some(true),
    ),
    (
        "boolean",
        r#"<c t="b"><f>1+1</f><v>1</v></c>"#,
        Some(2.0),
        Some(true),
    ),
    (
        "error",
        r#"<c t="e"><f>1+1</f><v>1</v></c>"#,
        Some(2.0),
        Some(true),
    ),
    (
        "shared",
        r#"<c><f t="shared" ref="A1" si="0">1+1</f><v>7</v></c>"#,
        Some(2.0),
        Some(true),
    ),
    (
        "array",
        r#"<c><f t="array" ref="A1">1+1</f><v>7</v></c>"#,
        Some(2.0),
        Some(true),
    ),
    (
        "data_table",
        r#"<c><f t="dataTable" ref="A1"/><v>7</v></c>"#,
        None,
        None,
    ),
    (
        "inline_text",
        r#"<c t="inlineStr"><is><t>c</t></is><f>1+1</f></c>"#,
        Some(2.0),
        Some(true),
    ),
    // A function that the office calculates again whenever it loads the cell, whatever the cache.
    (
        "call_now",
        "<c><f>NOW()*0+3</f><v>7</v></c>",
        Some(3.0),
        Some(true),
    ),
    (
        "call_today",
        "<c><f>TODAY()*0+3</f><v>7</v></c>",
        Some(3.0),
        Some(true),
    ),
    (
        "call_rand",
        "<c><f>RAND()*0+3</f><v>7</v></c>",
        Some(3.0),
        Some(true),
    ),
    (
        "call_randbetween",
        "<c><f>RANDBETWEEN(1,1)*0+3</f><v>7</v></c>",
        Some(3.0),
        Some(true),
    ),
    (
        "call_offset",
        "<c><f>OFFSET(B2,0,0)*0+3</f><v>7</v></c>",
        Some(3.0),
        Some(true),
    ),
    (
        "call_indirect",
        r#"<c><f>INDIRECT("B2")*0+3</f><v>7</v></c>"#,
        Some(3.0),
        Some(true),
    ),
    (
        "call_info",
        r#"<c><f>INFO("numfile")*0+3</f><v>7</v></c>"#,
        Some(3.0),
        Some(true),
    ),
    (
        "call_cell",
        r#"<c><f>CELL("row",B2)*0+3</f><v>7</v></c>"#,
        Some(3.0),
        Some(true),
    ),
    (
        "call_hyperlink",
        r#"<c><f>HYPERLINK("x",1)*0+3</f><v>7</v></c>"#,
        Some(3.0),
        Some(true),
    ),
    (
        "call_randarray",
        "<c><f>_xlfn.RANDARRAY(1)*0+3</f><v>7</v></c>",
        Some(3.0),
        Some(true),
    ),
    (
        "call_formulatext",
        "<c><f>_xlfn.FORMULATEXT(B2)</f><v>7</v></c>",
        None,
        Some(true),
    ),
    // A text that does not compile is an error in the office, whatever the cache.
    ("text_blank", "<c><f>  </f><v>7</v></c>", None, Some(true)),
    (
        "text_dangling_operator",
        "<c><f>1+</f><v>7</v></c>",
        None,
        Some(true),
    ),
    (
        "text_unclosed_call",
        "<c><f>SUM(1,2</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "text_double_operator",
        "<c><f>1**2</f><v>7</v></c>",
        None,
        Some(true),
    ),
    (
        "text_unknown_function",
        "<c><f>NOSUCH(1)</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_leading_operator",
        r"<c><f>*2</f><v>7</v></c>",
        None,
        Some(true),
    ),
    (
        "form_two_operands",
        r"<c><f>1 2</f><v>7</v></c>",
        None,
        Some(true),
    ),
    (
        "form_closing_paren",
        r"<c><f>1+1)</f><v>7</v></c>",
        None,
        Some(true),
    ),
    (
        "form_open_group",
        r"<c><f>(1+1</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_empty_group",
        r"<c><f>()</f><v>7</v></c>",
        None,
        Some(true),
    ),
    (
        "form_open_empty_call",
        r"<c><f>SUM(</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_trailing_comma",
        r"<c><f>SUM(1,</f><v>7</v></c>",
        None,
        Some(true),
    ),
    (
        "form_semicolon_call",
        r"<c><f>SUM(1;2)</f><v>7</v></c>",
        None,
        Some(true),
    ),
    (
        "form_union",
        r"<c><f>SUM((1,2))</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_open_text",
        r#"<c><f>"a</f><v>7</v></c>"#,
        Some(7.0),
        Some(false),
    ),
    (
        "form_range_end",
        r"<c><f>A1:</f><v>7</v></c>",
        None,
        Some(true),
    ),
    (
        "form_array_ok",
        r"<c><f>SUM({1,2;3,4})</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_array_ragged",
        r"<c><f>SUM({1,2;3})</f><v>7</v></c>",
        None,
        Some(true),
    ),
    (
        "form_percent",
        r"<c><f>1%</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_unary",
        r"<c><f>-1</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_lone_equals",
        r"<c><f>=1</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_sheet_ref",
        r"<c><f>S1!A1+0</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_bad_sheet",
        r"<c><f>Nope!A1</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_name",
        r"<c><f>undefined_name+1</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_concat",
        r"<c><f>1&amp;2</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_dotted",
        r"<c><f>1.2.3</f><v>7</v></c>",
        None,
        Some(true),
    ),
    (
        "form_error_literal",
        r"<c><f>#N/A</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_bad_error",
        r"<c><f>#NOPE!</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_newline",
        "<c><f>ROUND(\n  1+\n 1,\n 0)</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_tab",
        "<c><f>1+\t1</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_carriage_return",
        "<c><f>1+&#13;1</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    (
        "form_text_with_newline",
        "<c><f>LEN(\"a\nb\")</f><v>7</v></c>",
        Some(7.0),
        Some(false),
    ),
    // A call that is not one of those keeps its cache: the name only looks like a volatile one.
    (
        "call_name_in_text",
        r#"<c><f>LEN("NOW()")*0+3</f><v>7</v></c>"#,
        Some(7.0),
        Some(false),
    ),
];

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn plain_number_cache_trusted() -> Result<(), Box<dyn StdError>> {
    let mut cases = Vec::new();
    for (index, (name, cell, _, _)) in FORMULA_CACHES.iter().enumerate() {
        let rows = format!(
            r#"<row r="1">{}</row>"#,
            cell.replacen("<c", r#"<c r="A1""#, 1)
        );
        let path = format!("{CRAFTED_DIR}/cache_{index}.xlsx");
        fs::write(
            &path,
            single_sheet_package_with(&rows, None, "")?.into_inner(),
        )?;
        cases.push(Case {
            name: (*name).to_owned(),
            sheets: vec![spec("Dummy", &[])],
            ops: vec![Op::Open { path, filter: None }],
            reads: vec![Read {
                sheet: "S1".to_owned(),
                range: "A1".to_owned(),
            }],
        });
    }
    let observed = oracle::run(&cases)?.into_observed()?;
    let mut differences = Vec::new();
    for (index, ((name, _, number, stale), case)) in
        FORMULA_CACHES.iter().zip(&observed).enumerate()
    {
        let shown = match &case.reads[0].cells[0][0] {
            CellValue::Number { v, .. } => Some(*v),
            _ => None,
        };
        if shown != *number {
            differences.push(format!(
                "{name}: the oracle shows {shown:?}, expected {number:?}"
            ));
        }

        let workbook =
            sheetrs_xlsx::read(File::open(format!("{CRAFTED_DIR}/cache_{index}.xlsx"))?)?;
        let cell = workbook
            .sheet("S1")
            .and_then(|sheet| sheet.get(CellPos { row: 0, col: 0 }));
        let flagged = cell.map(|cell| cell.stale);
        if flagged != *stale {
            differences.push(format!(
                "{name}: the reader flags {flagged:?}, expected {stale:?}"
            ));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

/// The cells with the error of a reference and what `LibreOffice` reads of each: the error alone
/// is the error of a reference only after a formula in its column that is a sheet of the workbook
/// and the error, and while no other formula comes between; the run ends with the column.
const REFERENCE_ERRORS: &[(&str, &str)] = &[
    ("A1", "#REF!"),
    ("A2", "S1!#ref!"),
    ("A3", "#REF!"),
    ("A4", "#REF!"),
    ("A5", "#ref!"),
    ("A6", "#REF!"),
    ("A7", "S1!#ref!"),
    ("A8", "SUM(#REF!)"),
    ("A9", "#REF!"),
    ("A10", "S1!#ref!"),
    ("A11", "S1!#ref!+1"),
    ("A12", "#REF!"),
    ("A13", "S1!#ref!"),
    ("A14", "1+1"),
    ("A15", "#REF!"),
    ("B1", "#REF!"),
    ("B2", "S1!#ref!"),
    ("B4", "#REF!"),
    ("B5", "1+1"),
    ("B6", "#REF!"),
    ("C3", "S1!#ref!"),
    ("D1", "#REF!"),
];

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn reference_error_alone_follows_sheet_error() -> Result<(), Box<dyn StdError>> {
    let mut by_row: BTreeMap<u32, String> = BTreeMap::new();
    for (address, text) in REFERENCE_ERRORS {
        let row: u32 = address[1..].parse()?;
        write!(
            by_row.entry(row).or_default(),
            r#"<c r="{address}" t="e"><f>{}</f><v>#REF!</v></c>"#,
            text.replace('&', "&amp;")
        )?;
    }
    let mut rows = String::new();
    for (row, cells) in &by_row {
        write!(rows, r#"<row r="{row}">{cells}</row>"#)?;
    }
    let path = format!("{CRAFTED_DIR}/reference_errors.xlsx");
    fs::write(
        &path,
        single_sheet_package_with(&rows, None, "")?.into_inner(),
    )?;
    let case = Case {
        name: "reference_errors".to_owned(),
        sheets: vec![spec("Dummy", &[])],
        ops: vec![Op::Open {
            path: path.clone(),
            filter: None,
        }],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: "A1:D15".to_owned(),
        }],
    };
    let observed = oracle::run(&[case])?.into_observed()?;
    let workbook = sheetrs_xlsx::read(File::open(path)?)?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    for (address, text) in REFERENCE_ERRORS {
        // A formula that holds no error only breaks the run.
        if !text.contains('#') {
            continue;
        }
        let row: usize = address[1..].parse()?;
        let col = usize::from(address.as_bytes()[0] - b'A');
        // The oracle gives 524 for the error of a reference and 525 for a name not found.
        let CellValue::Error { code, .. } = &observed[0].reads[0].cells[row - 1][col] else {
            return Err(format!("{address}: the oracle shows no error").into());
        };
        let held = sheet
            .get(CellPos {
                row: u32::try_from(row - 1)?,
                col: u32::try_from(col)?,
            })
            .and_then(|cell| cell.formula);
        let model = match held {
            Some(sheetrs_core::FormulaRef::Text(held))
                if held == "#REF!" || held.to_ascii_uppercase().contains("!#REF!") =>
            {
                524
            }
            _ => 525,
        };
        assert_eq!(model, *code, "{address} ({text}): the oracle says {code}");
    }
    Ok(())
}

/// Formulas with ranges of one cell and with forms that look like them, by cell of the column B.
const ONE_CELL_RANGES: &[(&str, &str)] = &[
    ("B1", "SUM(A1:A1)"),
    ("B2", "SUM($A$1:A1)"),
    ("B3", "SUM(A1:$A$1)"),
    ("B4", "SUM($A$1:$A$1)"),
    ("B5", "SUM(S1!A1:A1)"),
    ("B6", "A1:A1"),
    ("B7", "SUM(A:A)"),
    ("B8", "SUM(1:1)"),
    ("B9", "SUM(A1:A1,A2:A2)"),
    ("B10", "ROWS(A1:A1)"),
    ("B11", "SUM(A$1:A1)"),
    ("B12", "OFFSET(A1:A1,0,0)"),
    ("B13", "\"A1:A1\"&\"x\""),
    ("B14", "SUM(A1:A10)"),
    ("B15", "SUM( A1:A1 )"),
];

/// The text of the `<f>` element of each cell of the text of a sheet, by address.
fn formula_texts(sheet: &str) -> BTreeMap<String, String> {
    sheet
        .split("<c r=\"")
        .skip(1)
        .filter_map(|cell| {
            let address = cell.split('"').next()?;
            let start = cell.find("<f")?;
            let body = &cell[start..];
            let text = &body[body.find('>')? + 1..body.find("</f>")?];
            Some((address.to_owned(), text.to_owned()))
        })
        .collect()
}

/// The text of each defined name of the workbook part of an XLSX package, by name.
fn defined_names(bytes: Vec<u8>) -> Result<BTreeMap<String, String>, Box<dyn StdError>> {
    use std::io::Read as _;
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes))?;
    let mut text = String::new();
    archive
        .by_name("xl/workbook.xml")?
        .read_to_string(&mut text)?;
    Ok(text
        .split("<definedName ")
        .skip(1)
        .filter_map(|element| {
            let name = element.split("name=\"").nth(1)?.split('"').next()?;
            let body = &element[element.find('>')? + 1..element.find("</definedName>")?];
            Some((name.to_owned(), body.to_owned()))
        })
        .collect())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn one_cell_ranges_saved_as_cells() -> Result<(), Box<dyn StdError>> {
    let mut rows = String::new();
    for (index, (address, text)) in ONE_CELL_RANGES.iter().enumerate() {
        let row = index + 1;
        write!(
            rows,
            r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c><c r="{address}"><f>{}</f><v>1</v></c></row>"#,
            text.replace('&', "&amp;").replace('"', "&quot;")
        )?;
    }
    let names = r"<definedNames><definedName name='One'>S1!$A$1:$A$1</definedName><definedName name='Sum'>SUM(S1!$A$1:$A$1)</definedName><definedName name='Mixed'>S1!$A$1:A1</definedName></definedNames>"
        .replace('\'', "\"");
    let path = format!("{CRAFTED_DIR}/one_cell_ranges.xlsx");
    let saved = format!("{CRAFTED_DIR}/one_cell_ranges.oracle.xlsx");
    fs::write(
        &path,
        package_of_one_sheet(&rows, None, "", None, &names)?.into_inner(),
    )?;
    let case = Case {
        name: "one_cell_ranges".to_owned(),
        sheets: vec![spec("Dummy", &[])],
        ops: vec![
            Op::Open {
                path: path.clone(),
                filter: None,
            },
            Op::SaveAs {
                format: Format::Xlsx,
                path: saved.clone(),
                filter_options: None,
            },
        ],
        reads: vec![],
    };
    oracle::run(&[case])?.into_observed()?;
    let workbook = sheetrs_xlsx::read(File::open(&path)?)?;
    let mut written = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let written = written.into_inner();
    assert_eq!(
        formula_texts(&stored_cells(written.clone())?),
        formula_texts(&stored_cells(fs::read(&saved)?)?)
    );
    assert_eq!(defined_names(written)?, defined_names(fs::read(&saved)?)?);
    Ok(())
}

/// What a workbook can say about calculating on load, which `LibreOffice` ignores.
const CALCULATION_PROPERTIES: &[&str] = &[
    r#"<calcPr fullCalcOnLoad="1"/>"#,
    r#"<calcPr forceFullCalc="1"/>"#,
    r#"<calcPr calcMode="manual"/>"#,
    r#"<calcPr calcMode="manual" fullCalcOnLoad="1"/>"#,
];

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn full_calc_load() -> Result<(), Box<dyn StdError>> {
    let rows = r#"<row r="1"><c r="A1"><f>1+1</f><v>7</v></c></row>"#;
    let mut cases = Vec::new();
    for (index, calculation) in CALCULATION_PROPERTIES.iter().enumerate() {
        let path = format!("{CRAFTED_DIR}/calc_{index}.xlsx");
        fs::write(
            &path,
            package_of_one_sheet(rows, None, "", None, calculation)?.into_inner(),
        )?;
        cases.push(Case {
            name: format!("calc_{index}"),
            sheets: vec![spec("Dummy", &[])],
            ops: vec![Op::Open { path, filter: None }],
            reads: vec![Read {
                sheet: "S1".to_owned(),
                range: "A1".to_owned(),
            }],
        });
    }
    let observed = oracle::run(&cases)?.into_observed()?;
    for (index, case) in observed.iter().enumerate() {
        let shown = match &case.reads[0].cells[0][0] {
            CellValue::Number { v, .. } => Some(*v),
            _ => None,
        };
        assert_eq!(shown, Some(7.0), "{}: what the oracle shows", case.name);
        let workbook = sheetrs_xlsx::read(File::open(format!("{CRAFTED_DIR}/calc_{index}.xlsx"))?)?;
        let stale = workbook
            .sheet("S1")
            .and_then(|sheet| sheet.get(CellPos { row: 0, col: 0 }))
            .map(|cell| cell.stale);
        assert_eq!(stale, Some(false), "{}: what the reader flags", case.name);
    }
    Ok(())
}

/// A package of sheets named `S1`, `S2` and so on, each with the `state` attribute that
/// `states` gives it (none when it is empty) and a number in its cell A1.
fn sheets_package(
    states: &[&str],
    properties: &str,
) -> Result<std::io::Cursor<Vec<u8>>, Box<dyn StdError>> {
    let mut sheets = String::new();
    let mut relationships = String::new();
    let mut content_types = String::from(
        r#"<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>"#,
    );
    let mut parts = Vec::new();
    for (index, state) in states.iter().enumerate() {
        let number = index + 1;
        let attribute = if state.is_empty() {
            String::new()
        } else {
            format!(r#" state="{state}""#)
        };
        write!(
            sheets,
            r#"<sheet name="S{number}" sheetId="{number}"{attribute} r:id="rId{number}"/>"#
        )?;
        write!(
            relationships,
            r#"<Relationship Id="rId{number}" Type="{REL_NS}/worksheet" Target="worksheets/sheet{number}.xml"/>"#
        )?;
        write!(
            content_types,
            r#"<Override PartName="/xl/worksheets/sheet{number}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#
        )?;
        parts.push((
            format!("xl/worksheets/sheet{number}.xml"),
            worksheet_xml(&format!(
                r#"<row r="1"><c r="A1"><v>{number}</v></c></row>"#
            )),
        ));
    }
    let mut files = vec![
        (
            "xl/workbook.xml".to_owned(),
            workbook_xml(&sheets, properties),
        ),
        (
            "xl/_rels/workbook.xml.rels".to_owned(),
            rels_xml(&relationships),
        ),
        (
            "[Content_Types].xml".to_owned(),
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{content_types}</Types>"#
            ),
        ),
        (
            "_rels/.rels".to_owned(),
            rels_xml(&format!(
                r#"<Relationship Id="rId1" Type="{REL_NS}/officeDocument" Target="xl/workbook.xml"/>"#
            )),
        ),
    ];
    files.extend(parts);
    let borrowed: Vec<(&str, String)> = files
        .iter()
        .map(|(name, text)| (name.as_str(), text.clone()))
        .collect();
    package(&borrowed)
}

/// The `state` attributes of a sheet of a workbook, spelled in many ways.
const SHEET_STATES: &[&str] = &[
    "",
    "visible",
    "hidden",
    "veryHidden",
    "Hidden",
    "VISIBLE",
    "bogus",
    " hidden",
    "hidden ",
    "very hidden",
    "veryhidden",
];

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn sheet_visibility_states() -> Result<(), Box<dyn StdError>> {
    let mut packages = Vec::new();
    for state in SHEET_STATES {
        packages.push(Package {
            name: format!("second[{state}]"),
            bytes: sheets_package(&["", state, ""], "")?.into_inner(),
            sheet: "S1".to_owned(),
            range: "A1:A1".to_owned(),
        });
    }
    // The first sheet carries the state, and a visible sheet follows it.
    for state in ["hidden", "veryHidden"] {
        packages.push(Package {
            name: format!("first[{state}]"),
            bytes: sheets_package(&[state, ""], "")?.into_inner(),
            sheet: "S2".to_owned(),
            range: "A1:A1".to_owned(),
        });
    }
    // A sheet that the workbook opens on is shown whatever its state says.
    for (name, states, active) in [
        ("active_second_both_hidden", ["hidden", "hidden", ""], "1"),
        ("active_third", ["hidden", "hidden", "hidden"], "2"),
        ("active_past_the_end", ["hidden", "", ""], "9"),
        ("active_negative", ["hidden", "", ""], "-1"),
        ("active_not_a_number", ["hidden", "", ""], "x"),
        ("active_very_hidden", ["", "veryHidden", ""], "1"),
        ("active_first_again", ["hidden", "hidden", ""], "0"),
        ("active_empty", ["hidden", "", ""], ""),
        ("active_with_spaces", ["hidden", "hidden", ""], " 1 "),
        ("active_prefix", ["hidden", "hidden", ""], "1x"),
        ("active_plus", ["hidden", "hidden", ""], "+1"),
    ] {
        packages.push(Package {
            name: name.to_owned(),
            bytes: sheets_package(
                &states,
                &format!(r#"<bookViews><workbookView activeTab="{active}"/></bookViews>"#),
            )?
            .into_inner(),
            sheet: "S3".to_owned(),
            range: "A1:A1".to_owned(),
        });
    }
    for (name, views) in [
        (
            "two_views",
            r#"<workbookView activeTab="1"/><workbookView activeTab="2"/>"#,
        ),
        (
            "view_without_attribute_then_view",
            r#"<workbookView/><workbookView activeTab="1"/>"#,
        ),
    ] {
        packages.push(Package {
            name: name.to_owned(),
            bytes: sheets_package(
                &["hidden", "hidden", "hidden"],
                &format!("<bookViews>{views}</bookViews>"),
            )?
            .into_inner(),
            sheet: "S3".to_owned(),
            range: "A1:A1".to_owned(),
        });
    }
    crafted::assert_reads_as_the_oracle(
        CRAFTED_DIR,
        "sheet_state",
        "xlsx",
        None,
        &packages,
        |path| Ok(sheetrs_xlsx::read(File::open(path)?)?),
        |_: &CellValue, _: Option<&Cell>| Leniency::Strict,
    )
}

/// One external link part of a package: its XML, and the relationship it has to the document,
/// if any, as (type, target, whether the target is external).
struct Link {
    xml: String,
    relationship: Option<(&'static str, String, bool)>,
    /// The text of the relationships part, which replaces the one made from `relationship`.
    relationships_text: Option<String>,
}

const BOOK: &str = r#"<externalBook r:id="rId1"><sheetNames><sheetName val="Sheet1"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>42</v></cell></row></sheetData></sheetDataSet></externalBook>"#;

fn link_xml(body: &str) -> String {
    format!(
        r#"<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="{REL_NS}">{body}</externalLink>"#
    )
}

/// A link to the document at `target`, with the usual relationship.
fn link_to(target: &str) -> Link {
    Link {
        xml: link_xml(BOOK),
        relationship: Some(("externalLinkPath", target.to_owned(), true)),
        relationships_text: None,
    }
}

/// A package whose workbook lists `references` (relationship ids; `links` answer in order as
/// `rId2`, `rId3` and so on) and whose cells hold numbers only.
fn external_package(
    references: &[&str],
    links: &[Link],
) -> Result<std::io::Cursor<Vec<u8>>, Box<dyn StdError>> {
    external_package_with(references, links, r#"<c r="A1"><v>42</v></c>"#)
}

/// As [`external_package`], with `first_cell` as the cell `A1`.
fn external_package_with(
    references: &[&str],
    links: &[Link],
    first_cell: &str,
) -> Result<std::io::Cursor<Vec<u8>>, Box<dyn StdError>> {
    let mut references_xml = String::new();
    for id in references {
        write!(references_xml, r#"<externalReference r:id="{id}"/>"#)?;
    }
    let workbook = format!(
        r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="{REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets><externalReferences>{references_xml}</externalReferences></workbook>"#
    );
    let mut relationships = format!(
        r#"<Relationship Id="rId1" Type="{REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>"#
    );
    let mut content_types = String::from(
        r#"<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#,
    );
    let mut files = vec![
        (
            "xl/worksheets/sheet1.xml".to_owned(),
            worksheet_xml(&format!(
                r#"<row r="1">{first_cell}<c r="B1"><v>43</v></c></row>"#
            )),
        ),
        (
            "_rels/.rels".to_owned(),
            rels_xml(&format!(
                r#"<Relationship Id="rId1" Type="{REL_NS}/officeDocument" Target="xl/workbook.xml"/>"#
            )),
        ),
    ];
    for (index, link) in links.iter().enumerate() {
        let number = index + 1;
        let id = index + 2;
        write!(
            relationships,
            r#"<Relationship Id="rId{id}" Type="{REL_NS}/externalLink" Target="externalLinks/externalLink{number}.xml"/>"#
        )?;
        write!(
            content_types,
            r#"<Override PartName="/xl/externalLinks/externalLink{number}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>"#
        )?;
        files.push((
            format!("xl/externalLinks/externalLink{number}.xml"),
            link.xml.clone(),
        ));
        if let Some(text) = &link.relationships_text {
            files.push((
                format!("xl/externalLinks/_rels/externalLink{number}.xml.rels"),
                text.clone(),
            ));
        } else if let Some((kind, target, external)) = &link.relationship {
            let mode = if *external {
                r#" TargetMode="External""#
            } else {
                ""
            };
            files.push((
                format!("xl/externalLinks/_rels/externalLink{number}.xml.rels"),
                rels_xml(&format!(
                    r#"<Relationship Id="rId1" Type="{REL_NS}/{kind}" Target="{target}"{mode}/>"#
                )),
            ));
        }
    }
    files.push(("xl/workbook.xml".to_owned(), workbook));
    files.push((
        "xl/_rels/workbook.xml.rels".to_owned(),
        rels_xml(&relationships),
    ));
    files.push((
        "[Content_Types].xml".to_owned(),
        format!(
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{content_types}</Types>"#
        ),
    ));
    let borrowed: Vec<(&str, String)> = files
        .iter()
        .map(|(name, text)| (name.as_str(), text.clone()))
        .collect();
    package(&borrowed)
}

/// Packages that link to other documents in the ways a file can.
fn external_link_cases() -> Vec<(String, Vec<&'static str>, Vec<Link>)> {
    let mut cases = Vec::new();
    for (name, target) in [
        ("file", "file:///tmp/other.xlsx"),
        ("relative", "other.xlsx"),
        ("relative_dot", "./other.xlsx"),
        ("http", "https://example.com/book.xlsx"),
        ("escaped", "file:///tmp/my%20book.xlsx"),
        ("windows_path", "C:\\x\\a.xlsx"),
        ("windows_url", "file:///C:/x/a.xlsx"),
        ("fragment", "file:///tmp/other.xlsx#Sheet1"),
        ("trailing_space", "file:///tmp/other.xlsx "),
        ("empty", ""),
        ("absolute_path", "/tmp/other.xlsx"),
        ("relative_folder", "sub/other.xlsx"),
        ("relative_space", "my book.xlsx"),
        ("windows_path_space", "C:\\my dir\\a.xlsx"),
        ("windows_slashes", "C:/x/a.xlsx"),
        ("windows_lower_drive", "c:\\x\\a.xlsx"),
        ("unc_path", "\\\\server\\share\\a.xlsx"),
        ("non_ascii", "file:///tmp/ä b.xlsx"),
        ("brackets", "file:///tmp/a[1].xlsx"),
        ("question_mark", "file:///tmp/a.xlsx?x=1"),
        ("upper_scheme", "FILE:///tmp/a.xlsx"),
        ("one_slash", "file:/tmp/a.xlsx"),
        ("dot_segments", "file:///tmp/x/../a.xlsx"),
        ("http_space", "http://x/a b.xlsx"),
        ("escaped_letter", "file:///tmp/a%41.xlsx"),
    ] {
        cases.push((
            format!("target[{name}]"),
            vec!["rId2"],
            vec![link_to(target)],
        ));
    }
    cases.push((
        "two_different".to_owned(),
        vec!["rId2", "rId3"],
        vec![link_to("file:///tmp/a.xlsx"), link_to("file:///tmp/b.xlsx")],
    ));
    cases.push((
        "two_the_same".to_owned(),
        vec!["rId2", "rId3"],
        vec![link_to("file:///tmp/a.xlsx"), link_to("file:///tmp/a.xlsx")],
    ));
    cases.push((
        "part_not_listed".to_owned(),
        vec![],
        vec![link_to("file:///tmp/a.xlsx")],
    ));
    cases.push((
        "reference_to_a_missing_part".to_owned(),
        vec!["rId2", "rId9"],
        vec![link_to("file:///tmp/a.xlsx")],
    ));
    cases.extend(broken_link_cases());
    cases
}

/// Packages whose external links are incomplete, of another kind or not well-formed.
fn broken_link_cases() -> Vec<(String, Vec<&'static str>, Vec<Link>)> {
    vec![
        (
            "book_without_relationship_id".to_owned(),
            vec!["rId2"],
            vec![Link {
                xml: link_xml(&BOOK.replace(r#" r:id="rId1""#, "")),
                relationship: Some(("externalLinkPath", "file:///tmp/a.xlsx".to_owned(), true)),
                relationships_text: None,
            }],
        ),
        (
            "book_with_another_relationship_id".to_owned(),
            vec!["rId2"],
            vec![Link {
                xml: link_xml(&BOOK.replace("rId1", "rId7")),
                relationship: Some(("externalLinkPath", "file:///tmp/a.xlsx".to_owned(), true)),
                relationships_text: None,
            }],
        ),
        (
            "without_a_relationships_part".to_owned(),
            vec!["rId2"],
            vec![Link {
                xml: link_xml(BOOK),
                relationship: None,
                relationships_text: None,
            }],
        ),
        (
            "relationship_of_another_type".to_owned(),
            vec!["rId2"],
            vec![Link {
                xml: link_xml(BOOK),
                relationship: Some(("hyperlink", "file:///tmp/a.xlsx".to_owned(), true)),
                relationships_text: None,
            }],
        ),
        (
            "ole_link".to_owned(),
            vec!["rId2"],
            vec![Link {
                xml: link_xml(
                    r#"<oleLink r:id="rId1" progId="Excel.Sheet.12"><oleItems><oleItem name="x"/></oleItems></oleLink>"#,
                ),
                relationship: Some(("oleObject", "file:///tmp/a.xlsx".to_owned(), true)),
                relationships_text: None,
            }],
        ),
        (
            "part_goes_wrong_after_the_book".to_owned(),
            vec!["rId2"],
            vec![Link {
                xml: link_xml(r#"<externalBook r:id="rId1"><sheetNames>"#),
                relationship: Some(("externalLinkPath", "file:///tmp/a.xlsx".to_owned(), true)),
                relationships_text: None,
            }],
        ),
        (
            "relationships_not_well_formed".to_owned(),
            vec!["rId2"],
            vec![Link {
                xml: link_xml(BOOK),
                relationship: None,
                relationships_text: Some("<Relationships><Relationship Id=".to_owned()),
            }],
        ),
        (
            "dde_link".to_owned(),
            vec!["rId2"],
            vec![Link {
                xml: link_xml(
                    r#"<ddeLink ddeService="svc" ddeTopic="topic"><ddeItems><ddeItem name="x"/></ddeItems></ddeLink>"#,
                ),
                relationship: None,
                relationships_text: None,
            }],
        ),
    ]
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn external_links() -> Result<(), Box<dyn StdError>> {
    let mut packages = Vec::new();
    for (name, references, links) in external_link_cases() {
        packages.push(Package {
            name,
            bytes: external_package(&references, &links)?.into_inner(),
            sheet: "S1".to_owned(),
            range: "A1:B1".to_owned(),
        });
    }
    crafted::assert_reads_as_the_oracle(
        CRAFTED_DIR,
        "external",
        "xlsx",
        None,
        &packages,
        |path| Ok(sheetrs_xlsx::read(File::open(path)?)?),
        |_: &CellValue, _: Option<&Cell>| Leniency::Strict,
    )
}

/// A formula that refers to a document by its number makes the office name the document by the
/// number when no link of the package names it.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn external_documents_named_by_number() -> Result<(), Box<dyn StdError>> {
    let formula = |text: &str| format!(r#"<c r="A1"><f>{text}</f><v>1</v></c>"#);
    let unterminated = || Link {
        xml: link_xml(r#"<externalBook r:id="rId1"</externalLink>"#),
        relationship: Some(("externalLinkPath", "file:///tmp/a.xlsx".to_owned(), true)),
        relationships_text: None,
    };
    let cases: Vec<(&str, Vec<&str>, Vec<Link>, String)> = vec![
        (
            "listed_book",
            vec!["rId2"],
            vec![link_to("file:///tmp/a.xlsx")],
            formula("[1]Sheet1!A1"),
        ),
        ("unlisted_book", vec![], vec![], formula("[1]Sheet1!A1")),
        (
            "unlisted_second_book",
            vec!["rId2"],
            vec![link_to("file:///tmp/a.xlsx")],
            formula("[2]Sheet1!A1+[1]Sheet1!A1"),
        ),
        (
            "two_unlisted",
            vec![],
            vec![],
            formula("[2]Sheet1!A1+[1]Sheet1!B1"),
        ),
        (
            "book_zero",
            vec!["rId2"],
            vec![link_to("file:///tmp/a.xlsx")],
            formula("[0]Sheet1!A1"),
        ),
        (
            "quoted_sheet_name",
            vec![],
            vec![],
            formula("'[3]My Sheet'!A1"),
        ),
        (
            "inside_a_text",
            vec![],
            vec![],
            formula(r#"CONCATENATE("[1]Sheet1!A1")"#),
        ),
        (
            "link_that_names_no_document",
            vec!["rId2"],
            vec![unterminated()],
            formula("[1]Sheet1!A1"),
        ),
        (
            "unterminated_link_not_used",
            vec!["rId2"],
            vec![unterminated()],
            r#"<c r="A1"><v>42</v></c>"#.to_owned(),
        ),
    ];
    let packages = cases
        .iter()
        .map(|(name, references, links, cell)| {
            Ok(Package {
                name: (*name).to_owned(),
                bytes: external_package_with(references, links, cell)?.into_inner(),
                sheet: "S1".to_owned(),
                range: "A1:B1".to_owned(),
            })
        })
        .collect::<Result<Vec<_>, Box<dyn StdError>>>()?;
    crafted::assert_reads_as_the_oracle(
        CRAFTED_DIR,
        "external_numbers",
        "xlsx",
        None,
        &packages,
        |path| Ok(sheetrs_xlsx::read(File::open(path)?)?),
        |expected, actual| leniency(expected, actual, true),
    )
}

/// A package of a case, by the name of the case.
type NamedPackage = (&'static str, Vec<u8>);

/// The packages whose formulas refer to documents by numbers that are not their places among the
/// documents: two links to one document, a link that names no document and a number that no link has.
fn numbered_documents() -> Result<Vec<NamedPackage>, Box<dyn StdError>> {
    let unterminated = || Link {
        xml: link_xml(r#"<externalBook r:id="rId1"</externalLink>"#),
        relationship: Some(("externalLinkPath", "file:///tmp/a.xlsx".to_owned(), true)),
        relationships_text: None,
    };
    let formula = |text: &str| format!(r#"<c r="A1"><f>{text}</f><v>1</v></c>"#);
    Ok(vec![
        (
            "repeated_link",
            external_package_with(
                &["rId2", "rId3", "rId4"],
                &[
                    link_to("file:///tmp/a.xlsx"),
                    link_to("file:///tmp/a.xlsx"),
                    link_to("file:///tmp/b.xlsx"),
                ],
                &formula("[3]Sheet1!A1+[2]Sheet1!A1+[1]Sheet1!A1+[5]Sheet1!A1"),
            )?
            .into_inner(),
        ),
        (
            "link_without_document",
            external_package_with(
                &["rId2", "rId3"],
                &[unterminated(), link_to("file:///tmp/b.xlsx")],
                &formula("'[2]Sheet1'!A1+[1]Sheet1!A1"),
            )?
            .into_inner(),
        ),
    ])
}

/// Each formula names the documents of the numbers it holds as the office names them.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn formulas_name_their_documents_as_the_office() -> Result<(), Box<dyn StdError>> {
    let mut paths = Vec::new();
    let mut models = Vec::new();
    for (name, bytes) in numbered_documents()? {
        let path = std::path::PathBuf::from(CRAFTED_DIR).join(format!("numbered_{name}.xlsx"));
        fs::write(&path, &bytes)?;
        paths.push(path);
        let workbook = sheetrs_xlsx::read(std::io::Cursor::new(bytes))?;
        models.push((
            name,
            sheetrs_testkit::lint_data::lines(&workbook, str::to_owned),
        ));
    }
    let dumps = sheetrs_testkit::lint_data::dump(&paths)?;
    let external = |lines: &[String]| -> Vec<String> {
        lines
            .iter()
            .filter(|line| line.starts_with("external\t"))
            .cloned()
            .collect()
    };
    for ((name, model), oracle) in models.iter().zip(&dumps) {
        assert!(!external(oracle).is_empty(), "{name}");
        assert_eq!(external(model), external(oracle), "{name}");
    }
    Ok(())
}

#[test]
fn formulas_name_documents_by_their_link() -> Result<(), Box<dyn StdError>> {
    let targets = |workbook: &sheetrs_core::Workbook, expression: &str| -> Vec<String> {
        workbook
            .external_links_in(expression)
            .iter()
            .map(|place| workbook.external_links()[*place].target.clone())
            .collect()
    };
    let documents = numbered_documents()?;
    let workbook = sheetrs_xlsx::read(std::io::Cursor::new(documents[0].1.clone()))?;
    assert_eq!(
        targets(
            &workbook,
            "[3]Sheet1!A1+[2]Sheet1!A1+[1]Sheet1!A1+[5]Sheet1!A1"
        ),
        ["file:///tmp/b.xlsx", "file:///tmp/a.xlsx"]
    );
    assert_eq!(workbook.external_link_numbered(5), None);
    let workbook = sheetrs_xlsx::read(std::io::Cursor::new(documents[1].1.clone()))?;
    assert_eq!(
        targets(&workbook, "'[2]Sheet1'!A1+[1]Sheet1!A1"),
        ["file:///tmp/b.xlsx"]
    );
    Ok(())
}

fn written_package(
    name: &str,
    cells: &[(CellPos, Cell)],
    range: &str,
) -> Result<Package, Box<dyn StdError>> {
    let mut workbook = sheetrs_core::Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (pos, cell) in cells {
        sheet.set(*pos, cell)?;
    }
    sheet.finish();
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut bytes)?;
    Ok(Package {
        name: name.to_owned(),
        bytes: bytes.into_inner(),
        sheet: "S1".to_owned(),
        range: range.to_owned(),
    })
}

fn constant(value: Value) -> Cell {
    Cell {
        value,
        formula: None,
        stale: false,
    }
}

/// `LibreOffice` loads what the writer produces as the reader does.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn written_workbooks_load() -> Result<(), Box<dyn StdError>> {
    let at = |row, col| CellPos { row, col };
    let numbers = [
        0.1 + 0.2,
        1e15,
        123_456_789_012_345.6,
        1.5e-5,
        -2.5e300,
        0.000_123,
        1.0 / 3.0,
    ];
    let numbers: Vec<_> = numbers
        .iter()
        .enumerate()
        .map(|(row, number)| {
            (
                at(u32::try_from(row).unwrap_or(0), 0),
                constant(Value::Number(*number)),
            )
        })
        .collect();
    let texts = vec![
        (
            at(0, 0),
            constant(Value::Text("a & b < c > \"d\" 'e'".into())),
        ),
        (
            at(1, 0),
            constant(Value::Text(" padded \n two lines\ttab".into())),
        ),
        (at(2, 0), constant(Value::Text("_x0041_ literal".into()))),
        (at(3, 0), constant(Value::Text("control \u{1} char".into()))),
        (at(4, 0), constant(Value::Text("ñandú 😀".into()))),
    ];
    let kinds = vec![
        (at(0, 0), constant(Value::Bool(true))),
        (at(0, 1), constant(Value::Bool(false))),
        (
            at(1, 0),
            constant(Value::Error(sheetrs_core::ErrorKind::DivZero)),
        ),
        (
            at(2, 0),
            Cell {
                value: Value::Number(3.0),
                formula: Some(Formula::Text("1+2".to_owned())),
                stale: false,
            },
        ),
    ];
    let packages = vec![
        written_package("numbers", &numbers, "A1:A7")?,
        written_package("texts", &texts, "A1:A5")?,
        written_package("kinds", &kinds, "A1:B3")?,
    ];
    crafted::assert_reads_as_the_oracle(
        CRAFTED_DIR,
        "written",
        "xlsx",
        None,
        &packages,
        |path| Ok(sheetrs_xlsx::read(File::open(path)?)?),
        |expected, actual| leniency(expected, actual, false),
    )
}

/// `LibreOffice` loads a package that was read and written back as it loads the original.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn written_back_package_loads() -> Result<(), Box<dyn StdError>> {
    let rows = r#"<row r="1" ht="30" customHeight="1"><c r="A1" s="0"><v>1.5</v></c><c r="B1" t="inlineStr"><is><t>texto &amp; m\u{e1}s</t></is></c></row><row r="2" hidden="1"><c r="A2"><f>A1*2</f><v>3</v></c></row>"#;
    let original = single_sheet_package_with(rows, None, "")?;
    let workbook = sheetrs_xlsx::read(original)?;
    let mut written = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let packages = vec![Package {
        name: "written_back".to_owned(),
        bytes: written.into_inner(),
        sheet: "S1".to_owned(),
        range: "A1:B2".to_owned(),
    }];
    crafted::assert_reads_as_the_oracle(
        CRAFTED_DIR,
        "written_back",
        "xlsx",
        None,
        &packages,
        |path| Ok(sheetrs_xlsx::read(File::open(path)?)?),
        |expected, actual| leniency(expected, actual, false),
    )
}

const NAME_CASES: &[(&str, &str)] = &[
    ("global", r#"<definedName name="G">S1!$A$1</definedName>"#),
    (
        "local",
        r#"<definedName name="L" localSheetId="1">S2!$A$1:$B$2</definedName>"#,
    ),
    (
        "same_name_in_two_scopes",
        r#"<definedName name="D">S1!$A$1</definedName><definedName name="D" localSheetId="0">S1!$A$2</definedName>"#,
    ),
    (
        "hidden_one",
        r#"<definedName name="H" hidden="1">S1!$A$1</definedName>"#,
    ),
    (
        "hidden_true",
        r#"<definedName name="H" hidden="true">S1!$A$1</definedName>"#,
    ),
    (
        "hidden_zero",
        r#"<definedName name="H" hidden="0">S1!$A$1</definedName>"#,
    ),
    (
        "hidden_on",
        r#"<definedName name="H" hidden="on">S1!$A$1</definedName>"#,
    ),
    (
        "hidden_local",
        r#"<definedName name="LH" localSheetId="0" hidden="1">S1!$A$1</definedName>"#,
    ),
    ("constant", r#"<definedName name="K">1+2</definedName>"#),
    (
        "empty_expression",
        r#"<definedName name="E"></definedName>"#,
    ),
    (
        "print_area_of_a_sheet",
        r#"<definedName name="_xlnm.Print_Area" localSheetId="0">S1!$A$1:$B$2</definedName>"#,
    ),
    (
        "print_titles_of_a_sheet",
        r#"<definedName name="_xlnm.Print_Titles" localSheetId="0">S1!$1:$1</definedName>"#,
    ),
    (
        "print_area_of_the_workbook",
        r#"<definedName name="_xlnm.Print_Area">S1!$A$1:$B$2</definedName>"#,
    ),
    (
        "filter_range",
        r#"<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">S1!$A$1:$B$2</definedName>"#,
    ),
    (
        "a_name_that_is_a_cell",
        r#"<definedName name="A1">S1!$A$1</definedName>"#,
    ),
    (
        "a_name_with_a_space",
        r#"<definedName name="a b">S1!$A$1</definedName>"#,
    ),
    (
        "case_repeats",
        r#"<definedName name="Bb">S1!$A$1</definedName><definedName name="bB">S1!$A$2</definedName><definedName name="BB">S1!$A$3</definedName>"#,
    ),
    (
        "exact_repeats",
        r#"<definedName name="Z">S1!$A$1</definedName><definedName name="Z">S1!$A$2</definedName>"#,
    ),
    (
        "sheet_beyond_the_last",
        r#"<definedName name="O" localSheetId="9">S1!$A$1</definedName>"#,
    ),
    (
        "sheet_not_a_number",
        r#"<definedName name="LT" localSheetId="x">S1!$A$1</definedName>"#,
    ),
    (
        "sheet_negative",
        r#"<definedName name="LN" localSheetId="-1">S1!$A$1</definedName>"#,
    ),
    (
        "sheet_with_a_suffix",
        r#"<definedName name="LP" localSheetId="1x">S1!$A$1</definedName>"#,
    ),
    ("without_a_name", "<definedName>S1!$A$1</definedName>"),
    (
        "with_an_empty_name",
        r#"<definedName name="">S1!$A$1</definedName>"#,
    ),
    (
        "external_reference",
        r#"<definedName name="X">[1]S1!$A$1</definedName>"#,
    ),
    (
        "external_reference_in_a_function",
        r#"<definedName name="XF">SUM([1]S1!$A$1,1)</definedName>"#,
    ),
    (
        "expression_with_equal_sign",
        r#"<definedName name="EQ">=S1!$A$1</definedName>"#,
    ),
    (
        "name_of_a_name",
        r#"<definedName name="N1">S1!$A$1</definedName><definedName name="N2">N1+1</definedName>"#,
    ),
];

fn names_package(definitions: &str) -> Result<Vec<u8>, Box<dyn StdError>> {
    let worksheet = worksheet_xml(r#"<row r="1"><c r="A1"><v>1</v></c></row>"#);
    let content_types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#;
    let sheets =
        r#"<sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="S2" sheetId="2" r:id="rId2"/>"#;
    let workbook = format!(
        r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="{REL_NS}"><sheets>{sheets}</sheets><definedNames>{definitions}</definedNames></workbook>"#
    );
    let relationships = rels_xml(
        r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>"#,
    );
    Ok(package(&[
        ("[Content_Types].xml", content_types.to_owned()),
        (
            "_rels/.rels",
            rels_xml(
                r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>"#,
            ),
        ),
        ("xl/workbook.xml", workbook),
        ("xl/_rels/workbook.xml.rels", relationships),
        ("xl/worksheets/sheet1.xml", worksheet.clone()),
        ("xl/worksheets/sheet2.xml", worksheet),
    ])?
    .into_inner())
}

/// The names of a workbook are those `LibreOffice` loads: which are kept, in which scope, hidden
/// or not, and under which name.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn defined_names_load() -> Result<(), Box<dyn StdError>> {
    let mut packages = Vec::new();
    for (name, definitions) in NAME_CASES {
        packages.push(Package {
            name: (*name).to_owned(),
            bytes: names_package(definitions)?,
            sheet: "S1".to_owned(),
            range: "A1:A1".to_owned(),
        });
    }
    crafted::assert_reads_as_the_oracle(
        CRAFTED_DIR,
        "names",
        "xlsx",
        None,
        &packages,
        |path| Ok(sheetrs_xlsx::read(File::open(path)?)?),
        |expected, actual| leniency(expected, actual, false),
    )
}

/// A package whose names were read is written with the same names, their expressions as
/// `LibreOffice` saves them.
#[test]
fn written_names_read_back() -> Result<(), Box<dyn StdError>> {
    for (name, definitions) in NAME_CASES {
        let Ok(workbook) = sheetrs_xlsx::read(std::io::Cursor::new(names_package(definitions)?))
        else {
            continue;
        };
        let mut written = std::io::Cursor::new(Vec::new());
        sheetrs_xlsx::write(&workbook, &mut written)?;
        let again = sheetrs_xlsx::read(std::io::Cursor::new(written.into_inner()))?;
        let texts: Vec<&str> = workbook.names().iter().map(|n| n.name.as_str()).collect();
        let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
        let context = sheetrs_formula::Context {
            names: &texts,
            sheets: Some(&sheets),
        };
        let saved: Vec<sheetrs_core::NamedExpression> = workbook
            .names()
            .iter()
            .map(|defined| sheetrs_core::NamedExpression {
                expression: sheetrs_formula::saved_ooxml_name(&defined.expression, context)
                    .into_owned(),
                ..defined.clone()
            })
            .collect();
        assert_eq!(again.names(), saved.as_slice(), "{name}");
    }
    Ok(())
}

/// The `v` elements of the first sheet of an XLSX package, in order.
fn stored_values(bytes: Vec<u8>) -> Result<Vec<String>, Box<dyn StdError>> {
    use std::io::Read as _;
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes))?;
    let mut text = String::new();
    archive
        .by_name("xl/worksheets/sheet1.xml")?
        .read_to_string(&mut text)?;
    Ok(text
        .split("<v>")
        .skip(1)
        .filter_map(|part| part.split("</v>").next().map(str::to_owned))
        .collect())
}

/// Numbers are stored as `LibreOffice` stores them: the same 15 digits, the same exponent.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn stored_numbers_match() -> Result<(), Box<dyn StdError>> {
    let mut state: u64 = 0x9E37_79B9_7F4A_7C15;
    let mut next = move || {
        state ^= state << 13;
        state ^= state >> 7;
        state ^= state << 17;
        state
    };
    let mut numbers = vec![
        0.1 + 0.2,
        1e15,
        1e16,
        1e-4,
        1e-5,
        1e-9,
        1e-10,
        f64::MAX,
        5e-324,
        1.0 / 3.0,
    ];
    for digits in 1_usize..=17 {
        for exponent in -16_i32..=18 {
            let mantissa: String = (0..digits)
                .map(|place| {
                    let digit = u8::try_from(next() % 10).unwrap_or(0);
                    char::from(b'0' + if place == 0 { digit.max(1) } else { digit })
                })
                .collect();
            if let Ok(number) =
                format!("{}.{}e{exponent}", &mantissa[..1], &mantissa[1..]).parse::<f64>()
            {
                numbers.push(number);
            }
        }
    }
    let cells: BTreeMap<String, CellInput> = numbers
        .iter()
        .enumerate()
        .map(|(row, number)| (format!("A{}", row + 1), CellInput::Number(*number)))
        .collect();
    let path = format!("{CRAFTED_DIR}/stored_numbers.xlsx");
    let case = Case {
        name: "stored_numbers".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells,
        }],
        ops: vec![Op::SaveAs {
            format: Format::Xlsx,
            path: path.clone(),
            filter_options: None,
        }],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: "A1:A1".to_owned(),
        }],
    };
    oracle::run(&[case])?.into_observed()?;
    let theirs = stored_values(fs::read(&path)?)?;
    let mut workbook = sheetrs_core::Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (row, number) in numbers.iter().enumerate() {
        sheet.set(
            CellPos {
                row: u32::try_from(row)?,
                col: 0,
            },
            &constant(Value::Number(*number)),
        )?;
    }
    sheet.finish();
    let mut written = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let ours = stored_values(written.into_inner())?;
    let differences: Vec<String> = numbers
        .iter()
        .zip(theirs.iter().zip(&ours))
        .filter(|(_, (a, b))| a != b)
        .map(|(number, (a, b))| format!("{number:?}: oracle {a}, written {b}"))
        .collect();
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    assert_eq!(theirs.len(), ours.len());
    Ok(())
}

/// The errors that a formula can leave are written as `LibreOffice` writes them: the codes that
/// only it has are `#VALUE!`, `#NAME?` or `#N/A` in the file.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn error_codes_written_as_libreoffice() -> Result<(), Box<dyn StdError>> {
    let cases: &[(&str, ErrorKind)] = &[
        ("=_xludf.f(1)", ErrorKind::Other("#ADDIN?".into())),
        ("=SQRT(-1)", ErrorKind::Other("Err:502".into())),
        ("=MIN(\"1\")", ErrorKind::Other("Err:504".into())),
        ("=MIN()", ErrorKind::Other("Err:511".into())),
        ("=T(#N/A)", ErrorKind::Other("Err:517".into())),
        ("=IFNA(;1)", ErrorKind::Other("Err:518".into())),
        ("=A7+1", ErrorKind::Other("Err:522".into())),
        ("=IRR(B1:B3)", ErrorKind::Other("Err:523".into())),
        (
            "=INDEX(_xlfn._xlws.FILTER({3,\"c\";1,\"a\"},{0;0}),1,1)",
            ErrorKind::Other("Err:533".into()),
        ),
        (
            "=INDEX(_xlfn._xlws.FILTER({3,\"c\";1,\"a\"},{\"a\";1}),1,1)",
            ErrorKind::Other("Err:536".into()),
        ),
        (
            "=_xlfn.XLOOKUP(2,{1,#N/A},{3,4})",
            ErrorKind::Other("Err:539".into()),
        ),
        ("=#SPILL!", ErrorKind::Other("#SPILL!".into())),
    ];
    let cells: BTreeMap<String, CellInput> = cases
        .iter()
        .enumerate()
        .map(|(row, (text, _))| (format!("A{}", row + 1), formula(text)))
        .collect();
    let path = format!("{CRAFTED_DIR}/error_codes.xlsx");
    let case = Case {
        name: "error_codes".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells,
        }],
        ops: vec![Op::SaveAs {
            format: Format::Xlsx,
            path: path.clone(),
            filter_options: None,
        }],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: "A1:A1".to_owned(),
        }],
    };
    oracle::run(&[case])?.into_observed()?;
    let theirs = stored_values(fs::read(&path)?)?;
    let mut workbook = sheetrs_core::Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (row, (_, kind)) in cases.iter().enumerate() {
        sheet.set(
            CellPos {
                row: u32::try_from(row)?,
                col: 0,
            },
            &constant(Value::Error(kind.clone())),
        )?;
    }
    sheet.finish();
    let mut written = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let ours = stored_values(written.into_inner())?;
    let differences: Vec<String> = cases
        .iter()
        .zip(theirs.iter().zip(&ours))
        .filter(|(_, (a, b))| a != b)
        .map(|((text, _), (a, b))| format!("{text}: oracle {a}, written {b}"))
        .collect();
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    assert_eq!(theirs.len(), ours.len());
    Ok(())
}

/// `LibreOffice` does not write the cell attributes `cm`, `vm` and `ph` of a cell it loaded.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn cell_metadata_not_saved() -> Result<(), Box<dyn StdError>> {
    let rows = r#"<row r="1"><c r="A1" cm="1"><f t="array" ref="A1:A2">SEQUENCE(2)</f><v>1</v></c><c r="B1" vm="1"><v>5</v></c><c r="C1" ph="1" t="inlineStr"><is><t>x</t></is></c></row>"#;
    let input = format!("{CRAFTED_DIR}/metadata_in.xlsx");
    let output = format!("{CRAFTED_DIR}/metadata_out.xlsx");
    fs::write(
        &input,
        single_sheet_package_with(rows, None, "")?.into_inner(),
    )?;
    let case = Case {
        name: "metadata".to_owned(),
        sheets: vec![spec("Dummy", &[])],
        ops: vec![
            Op::Open {
                path: input,
                filter: None,
            },
            Op::SaveAs {
                format: Format::Xlsx,
                path: output.clone(),
                filter_options: None,
            },
        ],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: "A1:A1".to_owned(),
        }],
    };
    oracle::run(&[case])?.into_observed()?;
    let saved = stored_cells(fs::read(&output)?)?;
    for attribute in [" cm=\"", " vm=\"", " ph=\""] {
        assert!(!saved.contains(attribute), "{attribute} was written");
    }
    Ok(())
}

/// The text of the first sheet of an XLSX package.
fn stored_cells(bytes: Vec<u8>) -> Result<String, Box<dyn StdError>> {
    use std::io::Read as _;
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes))?;
    let mut text = String::new();
    archive
        .by_name("xl/worksheets/sheet1.xml")?
        .read_to_string(&mut text)?;
    Ok(text)
}

/// The `state` of every sheet in the workbook part of an XLSX package.
fn sheet_states(bytes: Vec<u8>) -> Result<Vec<String>, Box<dyn StdError>> {
    use std::io::Read as _;
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes))?;
    let mut text = String::new();
    archive
        .by_name("xl/workbook.xml")?
        .read_to_string(&mut text)?;
    Ok(text
        .split("<sheet ")
        .skip(1)
        .map(|element| {
            element
                .split("state=\"")
                .nth(1)
                .and_then(|rest| rest.split('"').next())
                .unwrap_or("visible")
                .to_owned()
        })
        .collect())
}

/// A sheet that cannot be shown again is written as hidden, by `LibreOffice` and by the writer.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn very_hidden_sheets_saved_hidden() -> Result<(), Box<dyn StdError>> {
    let sheets = r#"<sheet name="A" sheetId="1" r:id="rId1"/><sheet name="B" sheetId="2" state="hidden" r:id="rId2"/><sheet name="C" sheetId="3" state="veryHidden" r:id="rId3"/>"#;
    let worksheet = worksheet_xml(r#"<row r="1"><c r="A1"><v>1</v></c></row>"#);
    let relationship = |number: u32| {
        format!(
            r#"<Relationship Id="rId{number}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{number}.xml"/>"#
        )
    };
    let overrides = (1..=3).fold(String::new(), |mut text, number| {
        let _ = write!(text, r#"<Override PartName="/xl/worksheets/sheet{number}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#);
        text
    });
    let input = package(&[
        ("[Content_Types].xml", format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>{overrides}</Types>"#)),
        ("_rels/.rels", rels_xml(r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>"#)),
        ("xl/workbook.xml", workbook_xml(sheets, "")),
        ("xl/_rels/workbook.xml.rels", rels_xml(&format!("{}{}{}", relationship(1), relationship(2), relationship(3)))),
        ("xl/worksheets/sheet1.xml", worksheet.clone()),
        ("xl/worksheets/sheet2.xml", worksheet.clone()),
        ("xl/worksheets/sheet3.xml", worksheet),
    ])?
    .into_inner();
    let (source, output) = (
        format!("{CRAFTED_DIR}/states_in.xlsx"),
        format!("{CRAFTED_DIR}/states_out.xlsx"),
    );
    fs::write(&source, &input)?;
    let case = Case {
        name: "states".to_owned(),
        sheets: vec![spec("Dummy", &[])],
        ops: vec![
            Op::Open {
                path: source,
                filter: None,
            },
            Op::SaveAs {
                format: Format::Xlsx,
                path: output.clone(),
                filter_options: None,
            },
        ],
        reads: vec![Read {
            sheet: "A".to_owned(),
            range: "A1:A1".to_owned(),
        }],
    };
    oracle::run(&[case])?.into_observed()?;
    let theirs = sheet_states(fs::read(&output)?)?;
    let workbook = sheetrs_xlsx::read(std::io::Cursor::new(input))?;
    let mut written = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    assert_eq!(sheet_states(written.into_inner())?, theirs);
    assert_eq!(theirs, ["visible", "hidden", "hidden"]);
    Ok(())
}

/// Worksheet parts whose elements are in another namespace, nested or closed in another order,
/// as (name, the whole part).
fn part_variants() -> Vec<(&'static str, String)> {
    [
        namespace_variants(),
        nesting_variants(),
        malformed_variants(),
    ]
    .concat()
}

/// Parts whose elements are in another namespace than the one of spreadsheets, or in none.
fn namespace_variants() -> Vec<(&'static str, String)> {
    let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let sheet = |inner: &str| format!(r#"<worksheet xmlns="{main}">{inner}</worksheet>"#);
    let cell = |address: &str, value: &str| format!(r#"<c r="{address}"><v>{value}</v></c>"#);
    vec![
        (
            "child_of_foreign_element",
            sheet(
                r#"<sheetData><row r="1"><c r="A1"><x:ext xmlns:x="urn:other"><v>9</v></x:ext></c><c r="B1"><x:ext xmlns:x="urn:other"><v>9</v></x:ext><v>1</v></c></row></sheetData>"#,
            ),
        ),
        (
            "inline_text_foreign",
            sheet(
                r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><x:t xmlns:x="urn:other">a</x:t><t>b</t></is></c><c r="B1" t="inlineStr"><is><x:r xmlns:x="urn:other"><t>c</t></x:r></is></c></row></sheetData>"#,
            ),
        ),
        (
            "repeated_attribute_in_formula",
            sheet(
                r#"<sheetData><row r="1"><c r="A1"><f t="normal" t="shared">1+1</f><v>2</v></c><c r="B1"><v>3</v></c></row></sheetData>"#,
            ),
        ),
        (
            "repeated_attribute_dimension",
            sheet(
                r#"<dimension ref="A1" ref="B2"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#,
            ),
        ),
        (
            "prefixed_elements",
            format!(
                r#"<x:worksheet xmlns:x="{main}"><x:sheetData><x:row r="1"><x:c r="A1"><x:v>5</x:v></x:c></x:row></x:sheetData></x:worksheet>"#
            ),
        ),
        (
            "prefixed_value_only",
            sheet(
                r#"<sheetData xmlns:x="x"><row r="1"><c r="A1"><x:v>5</x:v></c><c r="B1"><v>6</v></c></row></sheetData>"#,
            ),
        ),
        (
            "foreign_namespace_row",
            sheet(&format!(
                r#"<sheetData><row xmlns="urn:other" r="1">{}</row><row r="2">{}</row></sheetData>"#,
                cell("A1", "1"),
                cell("A2", "2")
            )),
        ),
        (
            "no_namespace",
            format!(
                r#"<worksheet><sheetData><row r="1">{}</row></sheetData></worksheet>"#,
                cell("A1", "1")
            ),
        ),
        (
            "prefix_rebound_inside",
            sheet(&format!(
                r#"<sheetData><row r="1" xmlns="urn:other">{}</row><row r="2">{}</row></sheetData>"#,
                cell("A1", "1"),
                cell("A2", "2")
            )),
        ),
        (
            "foreign_root",
            format!(
                r#"<worksheet xmlns="urn:other"><sheetData><row r="1">{}</row></sheetData></worksheet>"#,
                cell("A1", "1")
            ),
        ),
    ]
}

/// Parts with cells and rows where the format does not put them.
fn nesting_variants() -> Vec<(&'static str, String)> {
    let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let sheet = |inner: &str| format!(r#"<worksheet xmlns="{main}">{inner}</worksheet>"#);
    let cell = |address: &str, value: &str| format!(r#"<c r="{address}"><v>{value}</v></c>"#);
    vec![
        (
            "cell_outside_row",
            sheet(&format!("<sheetData>{}</sheetData>", cell("A1", "1"))),
        ),
        (
            "row_outside_sheet_data",
            sheet(&format!(r#"<row r="1">{}</row>"#, cell("A1", "1"))),
        ),
        (
            "nested_rows",
            sheet(&format!(
                r#"<sheetData><row r="1"><row r="2">{}</row>{}</row></sheetData>"#,
                cell("A2", "2"),
                cell("B1", "1")
            )),
        ),
        (
            "nested_cells",
            sheet(
                r#"<sheetData><row r="1"><c r="A1"><c r="B1"><v>2</v></c><v>1</v></c></row></sheetData>"#,
            ),
        ),
        (
            "two_sheet_data",
            sheet(&format!(
                "<sheetData><row>{}</row></sheetData><sheetData><row>{}</row></sheetData>",
                cell("A1", "1"),
                cell("B1", "2")
            )),
        ),
        (
            "last_value_kept",
            sheet(
                r#"<sheetData><row r="1"><c r="A1"><v>1</v><v>2</v><v></v></c></row></sheetData>"#,
            ),
        ),
        (
            "mismatched_end_tags",
            sheet(
                r#"<sheetData><row r="1"><c r="A1"><v>1</v></row></c><row r="2"><c r="A2"><v>2</v></c></row></sheetData>"#,
            ),
        ),
        (
            "repeated_attributes",
            sheet(r#"<sheetData><row r="1" r="2"><c r="A1" r="B1"><v>1</v></c></row></sheetData>"#),
        ),
    ]
}

/// Parts that are not well-formed XML, or that overwrite the cells of an array.
fn malformed_variants() -> Vec<(&'static str, String)> {
    let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let sheet = |inner: &str| format!(r#"<worksheet xmlns="{main}">{inner}</worksheet>"#);
    vec![
        (
            "control_char_in_text",
            sheet(
                "<sheetData><row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>a\u{b}b</t></is></c><c r=\"B1\" t=\"str\"><v>a\u{b}b</v></c><c r=\"C1\"><v>1\u{b}</v></c></row></sheetData>",
            ),
        ),
        (
            "control_char_reference",
            sheet(
                r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>a&#11;b</t></is></c><c r="B1" t="str"><v>a&#1;b</v></c></row></sheetData>"#,
            ),
        ),
        (
            "undefined_entity",
            sheet(
                r#"<sheetData><row r="1"><c r="A1" t="str"><v>a&foo;b</v></c><c r="B1"><v>2</v></c></row></sheetData>"#,
            ),
        ),
        (
            "repeated_attribute_on_row",
            sheet(r#"<sheetData><row r="1" r="2"><c r="A1"><v>1</v></c></row></sheetData>"#),
        ),
        (
            "repeated_attribute_on_cell",
            sheet(
                r#"<sheetData><row r="1"><c r="A1" r="B1"><v>1</v></c><c r="C1"><v>2</v></c></row></sheetData>"#,
            ),
        ),
        (
            "repeated_cell_type",
            sheet(
                r#"<sheetData><row r="1"><c r="A1" t="str" t="n"><v>1</v></c></row></sheetData>"#,
            ),
        ),
        (
            "repeated_attribute_after_sheet_data",
            sheet(
                r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><sheetPr a="1" a="2"/>"#,
            ),
        ),
        (
            "end_tag_closes_other_in_cell",
            sheet(
                r#"<sheetData><row r="1"><c r="A1"><v>1</c><c r="B1"><v>2</v></c></row></sheetData>"#,
            ),
        ),
        (
            "end_tag_closes_other_in_row",
            sheet(
                r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></x><c r="B1"><v>2</v></c></row></sheetData>"#,
            ),
        ),
        (
            "end_tag_closes_other_after_sheet_data",
            sheet(r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><sheetPr></x>"#),
        ),
        (
            "unfinished_tag_after_sheet_data",
            format!(
                r#"<worksheet xmlns="{main}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><sheetPr a="1"</worksheet>"#
            ),
        ),
        (
            "boolean_over_array",
            sheet(
                r#"<sheetData><row r="1"><c r="A1"><f t="array" ref="A1:A2">1+1</f><v>2</v></c></row><row r="2"><c r="A2" t="b"><v>1</v></c></row></sheetData>"#,
            ),
        ),
        (
            "error_over_array",
            sheet(
                r#"<sheetData><row r="1"><c r="A1"><f t="array" ref="A1:A2">1+1</f><v>2</v></c></row><row r="2"><c r="A2" t="e"><v>#N/A</v></c></row></sheetData>"#,
            ),
        ),
        (
            "number_over_array",
            sheet(
                r#"<sheetData><row r="1"><c r="A1"><f t="array" ref="A1:A2">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><v>7</v></c></row></sheetData>"#,
            ),
        ),
    ]
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn worksheet_part_variants() -> Result<(), Box<dyn StdError>> {
    let mut failures = Vec::new();
    for (name, part) in part_variants() {
        let package = common::package(&[
            ("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></Types>".to_owned()),
            ("_rels/.rels", rels_xml(&format!(r#"<Relationship Id="rId1" Type="{REL_NS}/officeDocument" Target="xl/workbook.xml"/>"#))),
            ("xl/workbook.xml", workbook_xml(r#"<sheet name="S1" sheetId="1" r:id="rId1"/>"#, "")),
            ("xl/_rels/workbook.xml.rels", rels_xml(&format!(r#"<Relationship Id="rId1" Type="{REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>"#))),
            ("xl/worksheets/sheet1.xml", part),
        ])?;
        let outcome = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            crafted::assert_reads_as_the_oracle(
                CRAFTED_DIR,
                &format!("variant_{name}"),
                "xlsx",
                None,
                &[Package {
                    name: name.to_owned(),
                    bytes: package.into_inner(),
                    sheet: "S1".to_owned(),
                    range: "A1:C3".to_owned(),
                }],
                |path| Ok(sheetrs_xlsx::read(File::open(path)?)?),
                |expected, actual| leniency(expected, actual, false),
            )
        }));
        match outcome {
            Err(_) => failures.push(name.to_owned()),
            Ok(Err(error)) => failures.push(format!("{name}: {error}")),
            Ok(Ok(())) => {}
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
    Ok(())
}
