//! Test cases and observed values, in the JSON shape exchanged with the oracle script.

use std::collections::BTreeMap;

use serde::{Deserialize, Serialize};

/// A synthetic workbook, the operations applied to it and the ranges observed afterwards.
#[derive(Debug, Serialize)]
pub struct Case {
    pub name: String,
    pub sheets: Vec<SheetSpec>,
    pub ops: Vec<Op>,
    pub reads: Vec<Read>,
}

/// A sheet of a case: its name and its cells by A1 address.
#[derive(Debug, Clone, Serialize)]
pub struct SheetSpec {
    pub name: String,
    pub cells: BTreeMap<String, CellInput>,
}

/// The content of an input cell.
#[derive(Debug, Clone, Serialize)]
#[serde(untagged)]
pub enum CellInput {
    Number(f64),
    /// Text. A string starting with `=` is a formula in the UNO API grammar
    /// (English function names, `;` as argument separator).
    Text(String),
}

/// An operation applied to the workbook, in the order listed by the case.
///
/// Rows (`"2"`, `"2:3"`) are one-based and columns (`"B"`, `"B:C"`) are letters.
#[derive(Debug, Clone, Serialize)]
#[serde(tag = "op", rename_all = "snake_case")]
pub enum Op {
    DeleteRows {
        sheet: String,
        rows: String,
    },
    DeleteColumns {
        sheet: String,
        columns: String,
    },
    /// Inserts empty rows before the first row of the span, as many as the span has.
    AddRows {
        sheet: String,
        rows: String,
    },
    /// Inserts empty columns before the first column of the span, as many as the span has.
    AddColumns {
        sheet: String,
        columns: String,
    },
    DeleteSheet {
        sheet: String,
    },
    ToValues {
        sheet: String,
        range: String,
    },
    /// Defines a name for the expression, in the UNO grammar, of the workbook or of a sheet.
    AddName {
        name: String,
        expression: String,
        #[serde(skip_serializing_if = "Option::is_none")]
        sheet: Option<String>,
    },
    /// Removes a name of the workbook or of a sheet.
    DeleteName {
        name: String,
        #[serde(skip_serializing_if = "Option::is_none")]
        sheet: Option<String>,
    },
    /// Empties numbers, dates, texts and formulas of the cells a name of the workbook or of a
    /// sheet refers to (`XNamedRange.getReferredCells`), and keeps their formats.
    ClearNamed {
        name: String,
        #[serde(skip_serializing_if = "Option::is_none")]
        sheet: Option<String>,
    },
    /// Replaces every occurrence of `search` by `replace` in the cells of the range, with the
    /// search type of formulas (the default) or of values.
    FindReplace {
        sheet: String,
        range: String,
        search: String,
        replace: String,
        case_sensitive: bool,
        whole_cell: bool,
        values: bool,
        #[serde(flatten)]
        options: SearchOptions,
    },
    /// Looks for `search` in the cells of the range, one cell after the other as `findFirst` and
    /// `findNext` give them, with the search type of formulas or of values; the oracle reports
    /// the cells it found in [`Observed::found`], one list for each search of the case.
    Find {
        sheet: String,
        range: String,
        search: String,
        case_sensitive: bool,
        whole_cell: bool,
        values: bool,
        #[serde(flatten)]
        options: SearchOptions,
    },
    /// Empties numbers, dates, texts and formulas of the range and keeps its formats.
    Clear {
        sheet: String,
        range: String,
    },
    /// Puts the range on the clipboard, as Edit > Copy does. `range` is cells (`A1:C3`), rows
    /// (`2:3`) or columns (`B:C`); several areas are written with commas (`A1:A3,C1:C3`) and are
    /// one selection.
    Copy {
        sheet: String,
        range: String,
    },
    /// Puts the range on the clipboard and empties it, as Edit > Cut does. `range` is as in
    /// [`Op::Copy`].
    Cut {
        sheet: String,
        range: String,
    },
    /// Pastes the clipboard with its first cell at `cell`, as Edit > Paste does, with the
    /// warning about overwriting cells that hold data off.
    Paste {
        sheet: String,
        cell: String,
    },
    /// Gives the cells of the range a background color; the oracle reports the cells that have
    /// one.
    SetBackground {
        sheet: String,
        range: String,
        color: u32,
    },
    /// Gives the cells of the range a number format, in the English of the United States
    /// (`0.00`, `0%`, `YYYY-MM-DD`).
    SetNumberFormat {
        sheet: String,
        range: String,
        format: String,
    },
    /// Fills the range with an array formula, in the UNO grammar.
    SetArray {
        sheet: String,
        range: String,
        formula: String,
    },
    /// Hides rows, as the filter of the interface does; they are not deleted.
    HideRows {
        sheet: String,
        rows: String,
    },
    /// Applies the standard filter to `range` (as `A1:B10`, whose first row is the header) that
    /// keeps the rows whose cell in the column `column`, from zero, is greater than `above`; the
    /// other rows are hidden by the filter.
    FilterRows {
        sheet: String,
        range: String,
        column: u32,
        above: f64,
    },
    /// Hides columns, as the interface does; they are not deleted. `columns` is `B` or `B:D`.
    HideColumns {
        sheet: String,
        columns: String,
    },
    /// Shows columns that were hidden.
    ShowColumns {
        sheet: String,
        columns: String,
    },
    /// Gives rows a height, in hundredths of a millimeter, as the interface does.
    SetRowHeight {
        sheet: String,
        rows: String,
        height: i32,
    },
    /// Gives columns a width, in hundredths of a millimeter, as the interface does.
    SetColumnWidth {
        sheet: String,
        columns: String,
        width: i32,
    },
    /// Makes a sheet the one the workbook shows.
    ActivateSheet {
        sheet: String,
    },
    /// Adds an empty sheet at a position from zero.
    AddSheet {
        name: String,
        position: u32,
    },
    /// Copies a sheet to a position from zero. Without a `name` the copy is made with the name the
    /// office gives a copy that is not named (the oracle script lets the office name it).
    DuplicateSheet {
        sheet: String,
        #[serde(skip_serializing_if = "Option::is_none")]
        name: Option<String>,
        position: u32,
    },
    /// Moves a sheet so that it ends at a position from zero.
    MoveSheet {
        sheet: String,
        position: u32,
    },
    /// Renames a sheet.
    RenameSheet {
        sheet: String,
        name: String,
    },
    /// Renames a name of the workbook or of a sheet.
    RenameName {
        name: String,
        new_name: String,
        #[serde(skip_serializing_if = "Option::is_none")]
        sheet: Option<String>,
    },
    /// Hides a sheet; the only sheet that is shown cannot be hidden.
    HideSheet {
        sheet: String,
    },
    /// Shows a hidden sheet.
    ShowSheet {
        sheet: String,
    },
    /// Shows rows that were hidden.
    ShowRows {
        sheet: String,
        rows: String,
    },
    /// Opens a second document with `sheets`, beside the one of the case, which stays the first.
    /// The clipboard is the same for both. At the end the oracle observes the cells of `reads`
    /// of this document, in [`Observed::other`].
    AddDocument {
        sheets: Vec<SheetSpec>,
        reads: Vec<Read>,
    },
    /// Makes the document at `index` (0 for the one of the case, 1 for the second) the one that
    /// the operations that follow act on.
    UseDocument {
        index: u32,
    },
    /// Puts values or formulas in cells of a sheet, as typing them does: what depends on them is
    /// calculated when it is read, and nothing else is.
    SetCells {
        sheet: String,
        cells: BTreeMap<String, CellInput>,
    },
    Recalculate,
    RecalculateHard,
    /// Replaces the workbook with the one loaded from `path`, like File > Open. A text file
    /// is loaded with the import `filter` the case names, never with the one `LibreOffice`
    /// would guess.
    Open {
        path: String,
        #[serde(skip_serializing_if = "Option::is_none")]
        filter: Option<TextFilter>,
    },
    /// Adds a Basic module to the library of that name, which it creates when it is not there.
    AddBasicModule {
        library: String,
        module: String,
        source: String,
    },
    /// Saves the workbook as it is at this point, like File > Save As.
    SaveAs {
        format: Format,
        path: String,
        /// The token string of the filter options of a text export; the filter's own
        /// defaults when absent.
        #[serde(skip_serializing_if = "Option::is_none")]
        filter_options: Option<String>,
    },
}

/// How the oracle reads the text of a search.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize)]
#[serde(rename_all = "snake_case")]
pub enum SearchSyntax {
    /// The text as it is.
    #[default]
    Text,
    /// Wildcards, with `\` as the escape character.
    Wildcards,
    /// A regular expression.
    Regex,
}

/// The options of a search of the oracle that are off unless a case sets them.
#[derive(Debug, Clone, Copy, Default, Serialize)]
pub struct SearchOptions {
    pub syntax: SearchSyntax,
    /// The cells are visited row by row.
    pub by_row: bool,
    /// The rows that a filter hides are searched too.
    pub filtered: bool,
}

/// What the text import filter makes of a field that is quoted.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "snake_case")]
pub enum QuotedFields {
    /// A quoted field that looks like a number is a number.
    Detected,
    /// A quoted field is text.
    Text,
}

/// What the text import filter makes of dates, times, percentages, currencies and the other
/// numbers that are not plain decimals.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "snake_case")]
pub enum SpecialNumbers {
    /// They are text.
    Text,
    /// They are numbers.
    Detected,
}

/// What the text import filter makes of a field that starts with `=`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "snake_case")]
pub enum FormulaFields {
    /// It is text.
    Text,
    /// It is a formula.
    Evaluated,
}

/// What the text import filter does with the spaces around a field.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "snake_case")]
pub enum Spaces {
    /// They stay.
    Kept,
    /// They are dropped.
    Trimmed,
}

/// The options of the text import filter, which the oracle sets explicitly.
#[derive(Debug, Clone, Serialize)]
pub struct TextFilter {
    /// The field separator, as a character code.
    pub separator: u32,
    /// The text delimiter, as a character code; 0 for none.
    pub delimiter: u32,
    /// The character set code: 76 is UTF-8.
    pub charset: u32,
    /// The language of numbers and dates: 1033 is English (United States).
    pub language: u32,
    pub quoted_fields: QuotedFields,
    pub special_numbers: SpecialNumbers,
    pub formula_fields: FormulaFields,
    pub spaces: Spaces,
}

impl TextFilter {
    /// The filter that reads a comma-separated file of UTF-8 text with `"` as delimiter, for the
    /// English (United States) language, with every option off.
    #[must_use]
    pub const fn comma_separated() -> Self {
        Self {
            separator: 44,
            delimiter: 34,
            charset: 76,
            language: 1033,
            quoted_fields: QuotedFields::Detected,
            special_numbers: SpecialNumbers::Text,
            formula_fields: FormulaFields::Text,
            spaces: Spaces::Kept,
        }
    }
}

/// A file format the oracle can save.
#[derive(Debug, Clone, Copy, Serialize)]
#[serde(rename_all = "snake_case")]
pub enum Format {
    Xlsx,
    Ods,
    Csv,
}

/// A range whose cells are observed after the operations.
#[derive(Debug, Clone, Serialize)]
pub struct Read {
    pub sheet: String,
    pub range: String,
}

/// The values the oracle observed for one case.
#[derive(Debug, Deserialize)]
pub struct Observed {
    pub name: String,
    pub reads: Vec<ReadResult>,
    /// The sheets of the workbook after the operations, in order.
    #[serde(default)]
    pub sheets: Vec<SheetState>,
    /// The name of the sheet the workbook shows.
    #[serde(default)]
    pub active_sheet: Option<String>,
    /// The documents the workbook refers to, sorted.
    #[serde(default)]
    pub external_links: Vec<String>,
    /// The (library, module) pairs of Basic code the workbook holds, sorted.
    #[serde(default)]
    pub basic_modules: Vec<(String, String)>,
    /// The names of the workbook, sorted by scope and name.
    #[serde(default)]
    pub named_ranges: Vec<NamedRangeState>,
    /// The cells with a background color in the first rows and columns of every sheet, which the
    /// oracle looks at only in a case that sets one.
    #[serde(default)]
    pub backgrounds: Vec<BackgroundState>,
    /// The cells that each [`Op::Find`] of the case found, as A1 addresses, in the order the
    /// oracle gave them.
    #[serde(default)]
    pub found: Vec<Vec<String>>,
    /// What the second document of a case that added one holds, observed as the first one is:
    /// its `reads` are the ones the [`Op::AddDocument`] named.
    #[serde(default)]
    pub other: Option<Box<Observed>>,
}

/// A cell with a background color, as the oracle observed it.
#[derive(Debug, Clone, PartialEq, Eq, Deserialize)]
pub struct BackgroundState {
    pub sheet: String,
    /// The address of the cell in A1 notation.
    pub cell: String,
    pub color: u32,
}

/// A name the oracle observed. Its content is in the grammar of the oracle, not in that of the
/// file.
#[derive(Debug, Clone, PartialEq, Eq, Deserialize)]
pub struct NamedRangeState {
    /// The sheet the name belongs to; `None` for a name of the workbook.
    pub scope: Option<String>,
    pub name: String,
    pub content: String,
    /// The flags of the name; 16 marks a hidden one.
    pub kind: u32,
}

/// A sheet of the workbook the oracle observed.
#[derive(Debug, Clone, PartialEq, Eq, Deserialize)]
pub struct SheetState {
    pub name: String,
    /// Whether the sheet is shown.
    pub visible: bool,
    /// The rows of the used area that are hidden, from zero.
    #[serde(default)]
    pub hidden_rows: Vec<u32>,
    /// The rows of the used area that a filter hides, from zero; they are in `hidden_rows` too.
    #[serde(default)]
    pub filtered_rows: Vec<u32>,
    /// The columns of the used area that are hidden, from zero.
    #[serde(default)]
    pub hidden_columns: Vec<u32>,
    /// The height of each row of the used area, in hundredths of a millimeter, for the first 256
    /// rows.
    #[serde(default)]
    pub row_heights: Vec<i32>,
    /// The width of each column of the used area, in hundredths of a millimeter, for the first 256
    /// columns.
    #[serde(default)]
    pub column_widths: Vec<i32>,
}

/// The cells of one [`Read`], by row and then column.
#[derive(Debug, Deserialize)]
pub struct ReadResult {
    pub sheet: String,
    pub range: String,
    pub cells: Vec<Vec<CellValue>>,
}

/// An observed cell. `formula` is present when the cell holds a formula.
#[derive(Debug, Clone, PartialEq, Deserialize)]
#[serde(tag = "t", rename_all = "snake_case")]
pub enum CellValue {
    Empty,
    Number {
        v: f64,
        formula: Option<String>,
    },
    /// An infinity or NaN, which JSON cannot hold: `v` is `inf`, `-inf` or `nan`.
    NonFinite {
        v: String,
        formula: Option<String>,
    },
    String {
        v: String,
        formula: Option<String>,
    },
    /// A formula that evaluates to an error: the oracle's error `code` and the text it displays.
    Error {
        code: u32,
        text: String,
        formula: Option<String>,
    },
}

#[cfg(test)]
mod tests {

    use serde_json::json;

    use super::*;

    #[test]
    fn case_serializes_script_shape() -> Result<(), serde_json::Error> {
        let case = Case {
            name: "delete_row".to_owned(),
            sheets: vec![SheetSpec {
                name: "S1".to_owned(),
                cells: BTreeMap::from([
                    ("A1".to_owned(), CellInput::Number(1.0)),
                    ("B1".to_owned(), CellInput::Text("=A1".to_owned())),
                ]),
            }],
            ops: vec![
                Op::DeleteRows {
                    sheet: "S1".to_owned(),
                    rows: "2:3".to_owned(),
                },
                Op::Recalculate,
            ],
            reads: vec![Read {
                sheet: "S1".to_owned(),
                range: "A1:B1".to_owned(),
            }],
        };
        assert_eq!(
            serde_json::to_value(&case)?,
            json!({
                "name": "delete_row",
                "sheets": [{"name": "S1", "cells": {"A1": 1.0, "B1": "=A1"}}],
                "ops": [
                    {"op": "delete_rows", "sheet": "S1", "rows": "2:3"},
                    {"op": "recalculate"}
                ],
                "reads": [{"sheet": "S1", "range": "A1:B1"}]
            })
        );
        Ok(())
    }

    #[test]
    fn set_cells_serializes_cells_by_address() -> Result<(), serde_json::Error> {
        let op = Op::SetCells {
            sheet: "S1".to_owned(),
            cells: BTreeMap::from([
                ("A1".to_owned(), CellInput::Number(2.5)),
                ("B1".to_owned(), CellInput::Text("x".to_owned())),
            ]),
        };
        assert_eq!(
            serde_json::to_value(&op)?,
            json!({"op": "set_cells", "sheet": "S1", "cells": {"A1": 2.5, "B1": "x"}})
        );
        Ok(())
    }

    #[test]
    fn clipboard_ops_serialize_range_or_cell() -> Result<(), serde_json::Error> {
        let ops = [
            Op::Copy {
                sheet: "S1".to_owned(),
                range: "A1:C3".to_owned(),
            },
            Op::Cut {
                sheet: "S1".to_owned(),
                range: "2:3".to_owned(),
            },
            Op::Paste {
                sheet: "S2".to_owned(),
                cell: "B5".to_owned(),
            },
            Op::SetBackground {
                sheet: "S1".to_owned(),
                range: "A1".to_owned(),
                color: 7,
            },
        ];
        assert_eq!(
            serde_json::to_value(ops)?,
            json!([
                {"op": "copy", "sheet": "S1", "range": "A1:C3"},
                {"op": "cut", "sheet": "S1", "range": "2:3"},
                {"op": "paste", "sheet": "S2", "cell": "B5"},
                {"op": "set_background", "sheet": "S1", "range": "A1", "color": 7}
            ])
        );
        Ok(())
    }

    #[test]
    fn second_document_ops_serialize() -> Result<(), serde_json::Error> {
        let ops = [
            Op::AddDocument {
                sheets: vec![SheetSpec {
                    name: "S1".to_owned(),
                    cells: BTreeMap::from([("A1".to_owned(), CellInput::Number(1.0))]),
                }],
                reads: vec![Read {
                    sheet: "S1".to_owned(),
                    range: "A1:B2".to_owned(),
                }],
            },
            Op::UseDocument { index: 1 },
        ];
        assert_eq!(
            serde_json::to_value(ops)?,
            json!([
                {
                    "op": "add_document",
                    "sheets": [{"name": "S1", "cells": {"A1": 1.0}}],
                    "reads": [{"sheet": "S1", "range": "A1:B2"}]
                },
                {"op": "use_document", "index": 1}
            ])
        );
        Ok(())
    }

    #[test]
    fn open_serializes_path() -> Result<(), serde_json::Error> {
        let op = Op::Open {
            path: "/tmp/book.xlsx".to_owned(),
            filter: None,
        };
        assert_eq!(
            serde_json::to_value(&op)?,
            json!({"op": "open", "path": "/tmp/book.xlsx"})
        );
        Ok(())
    }

    #[test]
    fn open_text_filter_serializes_options() -> Result<(), serde_json::Error> {
        let op = Op::Open {
            path: "/tmp/book.csv".to_owned(),
            filter: Some(TextFilter::comma_separated()),
        };
        let value = serde_json::to_value(&op)?;
        assert_eq!(value["filter"]["separator"], 44);
        assert_eq!(value["filter"]["special_numbers"], "text");
        Ok(())
    }

    #[test]
    fn saveas_serializes_format_path() -> Result<(), serde_json::Error> {
        let op = Op::SaveAs {
            format: Format::Xlsx,
            path: "/tmp/book.xlsx".to_owned(),
            filter_options: None,
        };
        assert_eq!(
            serde_json::to_value(&op)?,
            json!({"op": "save_as", "format": "xlsx", "path": "/tmp/book.xlsx"})
        );
        Ok(())
    }

    #[test]
    fn filter_rows_serializes_parameters() -> Result<(), serde_json::Error> {
        let op = Op::FilterRows {
            sheet: "S1".to_owned(),
            range: "A1:A11".to_owned(),
            column: 0,
            above: 8.0,
        };
        assert_eq!(
            serde_json::to_value(&op)?,
            json!({"op": "filter_rows", "sheet": "S1", "range": "A1:A11", "column": 0, "above": 8.0})
        );
        Ok(())
    }

    #[test]
    fn reported_filtered_rows_read() -> Result<(), serde_json::Error> {
        let state: SheetState = serde_json::from_value(
            json!({"name": "S1", "visible": true, "hidden_rows": [1, 2, 7], "filtered_rows": [1, 2]}),
        )?;
        assert_eq!(state.filtered_rows, [1, 2]);
        let older: SheetState = serde_json::from_value(json!({"name": "S1", "visible": true}))?;
        assert_eq!(older.filtered_rows, Vec::<u32>::new());
        Ok(())
    }

    #[test]
    fn observed_numbers_keep_every_bit() -> Result<(), Box<dyn std::error::Error>> {
        for text in [
            "6.934698245112694e276",
            "0.30000000000000004",
            "1.0000000000000002",
            "5e-324",
            "1.7976931348623157e308",
        ] {
            let expected: f64 = text.parse()?;
            let cell: CellValue = serde_json::from_str(&format!(r#"{{"t":"number","v":{text}}}"#))?;
            let CellValue::Number { v, .. } = cell else {
                return Err(format!("not a number: {cell:?}").into());
            };
            assert_eq!(v.to_bits(), expected.to_bits(), "{text}");
        }
        Ok(())
    }

    #[test]
    fn observed_cells_deserialize_typed() -> Result<(), serde_json::Error> {
        let cells: Vec<CellValue> = serde_json::from_value(json!([
            {"t": "empty"},
            {"t": "number", "v": 2.5},
            {"t": "number", "v": 4.0, "formula": "=SUM(A1:A2)"},
            {"t": "string", "v": "x"},
            {"t": "error", "code": 524, "text": "#REF!", "formula": "=$S2.A1"}
        ]))?;
        assert_eq!(
            cells,
            vec![
                CellValue::Empty,
                CellValue::Number {
                    v: 2.5,
                    formula: None
                },
                CellValue::Number {
                    v: 4.0,
                    formula: Some("=SUM(A1:A2)".to_owned())
                },
                CellValue::String {
                    v: "x".to_owned(),
                    formula: None
                },
                CellValue::Error {
                    code: 524,
                    text: "#REF!".to_owned(),
                    formula: Some("=$S2.A1".to_owned())
                },
            ]
        );
        Ok(())
    }
}
