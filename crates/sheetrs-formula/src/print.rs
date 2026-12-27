//! Writing a formula in the grammar of XLSX or in that of ODS.

use std::fmt::Write as _;

use sheetrs_core::{AxisRef, CellPos};

use crate::ast::{
    Area, Argument, Binary, Cell, Expr, Function, Kind, Link, Reference, Sheets, Unary,
};
use crate::catalog;

/// The grammar a formula is written in.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Dialect {
    /// XLSX: `Sheet!A1`, `,` between arguments.
    Ooxml,
    /// ODS, without its `of:=` prefix: `[$Sheet.A1]`, `;` between arguments.
    OpenFormula,
}

/// Writes `expression` in `dialect`.
#[must_use]
pub fn print(expression: &Expr, dialect: Dialect) -> String {
    print_at(expression, dialect, None)
}

/// Writes `expression` in `dialect`; with a `base`, the references are written in R1C1,
/// relative to that cell.
#[must_use]
pub fn print_at(expression: &Expr, dialect: Dialect, base: Option<CellPos>) -> String {
    let mut printer = Printer {
        base,
        dialect,
        native: false,
        decimal: '.',
        out: String::new(),
        parameters: Vec::new(),
    };
    printer.expression(expression);
    printer.out
}

/// Writes `expression` in the syntax that `LibreOffice` shows a formula in: `$Sheet.A1:B2` for a
/// reference, `,` between arguments, `~` for a union and `!` for an intersection.
#[must_use]
pub fn print_native(expression: &Expr) -> String {
    print_native_with(expression, '.')
}

/// Like [`print_native`], in the syntax of a locale whose decimal separator is `decimal`. With a
/// comma, arguments are separated by `;` and the columns of an inline array by `.`.
pub(crate) fn print_native_with(expression: &Expr, decimal: char) -> String {
    let mut printer = Printer {
        base: None,
        dialect: Dialect::Ooxml,
        native: true,
        decimal,
        out: String::new(),
        parameters: Vec::new(),
    };
    printer.expression(expression);
    printer.out
}

/// The specifier of a structured reference with `;` between its items, as
/// `[[#This Row];[a]]`; a comma inside a column name stays.
fn with_semicolon_items(specifier: &str) -> String {
    let mut depth = 0_u32;
    let mut escaped = false;
    specifier
        .chars()
        .map(|character| {
            let quoted = std::mem::replace(&mut escaped, false);
            match character {
                '\'' if !quoted => escaped = true,
                '[' if !quoted => depth += 1,
                ']' if !quoted => depth = depth.saturating_sub(1),
                ',' if depth == 1 => return ';',
                _ => {}
            }
            character
        })
        .collect()
}

struct Printer {
    /// Whether the syntax is the one `LibreOffice` shows, over the grammar of `dialect`.
    native: bool,
    /// The decimal separator of the syntax `LibreOffice` shows.
    decimal: char,
    /// The cell the formula is in, when the references are written in R1C1.
    base: Option<CellPos>,
    dialect: Dialect,
    out: String,
    /// The names that `LET` binds, which are written with the prefix `_xlpm.`.
    parameters: Vec<String>,
}

fn column_letters(index: u32) -> String {
    let mut letters = Vec::new();
    let mut rest = index + 1;
    while rest > 0 {
        let digit = u8::try_from((rest - 1) % 26).unwrap_or(0);
        letters.push(b'A' + digit);
        rest = (rest - 1) / 26;
    }
    letters.reverse();
    String::from_utf8_lossy(&letters).into_owned()
}

fn column(axis: AxisRef) -> String {
    format!(
        "{}{}",
        if axis.absolute { "$" } else { "" },
        column_letters(axis.index)
    )
}

fn row(axis: AxisRef) -> String {
    format!("{}{}", if axis.absolute { "$" } else { "" }, axis.index + 1)
}

fn cell(cell: Cell) -> String {
    format!("{}{}", column(cell.col), row(cell.row))
}

/// Whether a sheet name has to be quoted: unless it is made of letters, digits and underscores
/// and starts with a letter or an underscore, and is not an address of a cell, a position in
/// the other style of references, or a boolean.
fn needs_quotes(name: &str) -> bool {
    let mut characters = name.chars();
    let plain = characters
        .next()
        .is_some_and(|first| first.is_alphabetic() || first == '_')
        && name.chars().all(|c| c.is_alphanumeric() || c == '_');
    if !plain {
        return true;
    }
    let upper = name.to_ascii_uppercase();
    let letters = upper.bytes().take_while(u8::is_ascii_alphabetic).count();
    let digits = &upper[letters..];
    let cell = (1..=3).contains(&letters)
        && !digits.is_empty()
        && digits.bytes().all(|byte| byte.is_ascii_digit())
        && sheetrs_core::CellRef::from_a1(&upper).is_ok();
    let numbered = |text: &str| !text.is_empty() && text.bytes().all(|byte| byte.is_ascii_digit());
    let position = upper.strip_prefix('R').is_some_and(|rest| {
        numbered(rest)
            || rest
                .split_once('C')
                .is_some_and(|(row, column)| numbered(row) && numbered(column))
    }) || upper.strip_prefix('C').is_some_and(numbered);
    cell || position || upper == "TRUE" || upper == "FALSE"
}

/// The name of a sheet as it is written in a reference: quoted when it needs to be.
#[must_use]
pub fn sheet_name(name: &str) -> String {
    quoted(name)
}

/// Whether `text`, a formula of XLSX, has the name of a sheet before a `!` with quotes that the
/// printer would not write, or without the ones it would.
pub(crate) fn sheet_quotes_differ(text: &str) -> bool {
    let mut characters = text.char_indices().peekable();
    // Where the word that is being read starts, and the word before the last `:`.
    let mut word = None;
    let mut first = None;
    while let Some((at, character)) = characters.next() {
        if character.is_alphanumeric() || matches!(character, '_' | '.') {
            word.get_or_insert(at);
            continue;
        }
        let run = first.take();
        let before = word.take().map(|from| &text[from..at]);
        match character {
            ':' => first = before,
            '"' => while characters.next().is_some_and(|(_, c)| c != '"') {},
            // The `!` or `?` of an error is not the one of a sheet.
            '#' => {
                while characters
                    .next_if(|&(_, c)| c.is_ascii_alphanumeric() || matches!(c, '/' | '_'))
                    .is_some()
                {}
                characters.next_if(|&(_, c)| matches!(c, '!' | '?'));
            }
            '\'' => {
                let mut to = text.len();
                while let Some((found, c)) = characters.next() {
                    if c == '\'' && characters.next_if(|&(_, next)| next == '\'').is_none() {
                        to = found;
                        break;
                    }
                }
                // The number of another document is not part of the name, and a run of sheets
                // is quoted when either end needs it.
                let name = &text[at + 1..to];
                let name = name.rsplit_once(']').map_or(name, |(_, name)| name);
                if characters.peek().is_some_and(|&(_, c)| c == '!')
                    && !name.split(':').any(needs_quotes)
                {
                    return true;
                }
            }
            '!' if before.into_iter().chain(run).any(needs_quotes) && before.is_some() => {
                return true;
            }
            _ => {}
        }
    }
    false
}

fn quoted(name: &str) -> String {
    if needs_quotes(name) {
        format!("'{}'", name.replace('\'', "''"))
    } else {
        name.to_owned()
    }
}

/// The text of a number: 15 significant digits, in full from `1E-14` to below 2^53 when the number
/// is whole or below `1E15`, and with an exponent of three digits outside.
pub(crate) fn number(value: f64) -> String {
    let Some(found) = sheetrs_io::fifteen_digits(value) else {
        return if value.is_nan() {
            "NAN".to_owned()
        } else if value.is_infinite() {
            "INF".to_owned()
        } else if value.is_sign_negative() {
            "-0".to_owned()
        } else {
            "0".to_owned()
        };
    };
    let exact =
        value.abs() < 9_007_199_254_740_992.0 && (value.abs() <= 1e15 || value.fract() == 0.0);
    if (-14..=15).contains(&found.exponent) && exact {
        found.plain(value)
    } else {
        found.scientific(3)
    }
}

/// Whether a name is spelled like a cell address, which a defined name cannot be written as.
fn like_cell(name: &str) -> bool {
    let letters = name.bytes().take_while(u8::is_ascii_alphabetic).count();
    letters > 0
        && letters <= 3
        && name.len() > letters
        && name[letters..].bytes().all(|byte| byte.is_ascii_digit())
}

impl Printer {
    fn separator(&self) -> char {
        if self.native {
            return if self.decimal == ',' { ';' } else { ',' };
        }
        match self.dialect {
            // The oracle writes the arguments of a formula in R1C1 with `;`.
            Dialect::Ooxml if self.base.is_some() => ';',
            Dialect::Ooxml => ',',
            Dialect::OpenFormula => ';',
        }
    }

    fn expression(&mut self, expression: &Expr) {
        self.out.push_str(&expression.before);
        self.kind(&expression.kind);
    }

    fn kind(&mut self, kind: &Kind) {
        match kind {
            Kind::Number(value) if self.decimal != '.' => {
                let text = number(*value).replace('.', &self.decimal.to_string());
                self.out.push_str(&text);
            }
            Kind::Number(value) => self.out.push_str(&number(*value)),
            Kind::Text(text) => {
                let _ = write!(self.out, "\"{}\"", text.replace('"', "\"\""));
            }
            Kind::Boolean(value) => self.out.push_str(if *value { "TRUE()" } else { "FALSE()" }),
            // An error that is written alone is a name that is not found.
            Kind::Error(text) if text == "#REF!" => self.out.push_str("#ref!"),
            Kind::Error(text) => self.out.push_str(text),
            // The sheet that goes before the error is written as `LibreOffice` writes it: not at all.
            Kind::TableReference { table, specifier } => {
                self.out.push_str(table);
                if self.native && self.decimal == ',' {
                    self.out.push_str(&with_semicolon_items(specifier));
                } else {
                    self.out.push_str(specifier);
                }
            }
            Kind::ReferenceError(_) => self.out.push_str(match self.dialect {
                Dialect::Ooxml => "#REF!",
                Dialect::OpenFormula => "[#REF!]",
            }),
            Kind::Reference(reference) => self.reference(reference),
            Kind::Name { text, defined } => self.name(text, *defined),
            Kind::Call {
                function,
                arguments,
                close_before,
                ..
            } => self.call(function, arguments, close_before),
            Kind::Unary(signs, operand) => {
                for sign in signs {
                    self.out.push_str(&sign.before);
                    self.out.push(match sign.operator {
                        Unary::Negate => '-',
                        Unary::Plus => '+',
                    });
                }
                self.expression(operand);
            }
            Kind::Percent(operand, signs) => {
                self.expression(operand);
                for before in signs {
                    self.out.push_str(before);
                    self.out.push('%');
                }
            }
            Kind::Chain { first, links } => {
                self.expression(first);
                let mut left_is_number_or_error = first.is_number_or_error();
                for Link {
                    operator,
                    operator_before,
                    operand,
                } in links
                {
                    // An intersection with a number or an error written as an operand is a text
                    // that the office keeps with the space it was written with.
                    if *operator == Binary::Intersection
                        && self.dialect == Dialect::OpenFormula
                        && (left_is_number_or_error || operand.is_number_or_error())
                    {
                        self.out.push_str(if operator_before.is_empty() {
                            " "
                        } else {
                            operator_before
                        });
                    } else {
                        self.binary(*operator, operator_before);
                    }
                    self.expression(operand);
                    left_is_number_or_error = false;
                }
            }
            Kind::Group(inner, close_before) => {
                self.out.push('(');
                self.expression(inner);
                self.out.push_str(close_before);
                self.out.push(')');
            }
            Kind::Array(rows, close_before) => self.array(rows, close_before),
            Kind::Missing => {}
        }
    }

    fn binary(&mut self, operator: Binary, before: &str) {
        let (text, keep_space) = match (operator, self.dialect) {
            (Binary::Add, _) => ("+", true),
            (Binary::Subtract, _) => ("-", true),
            (Binary::Multiply, _) => ("*", true),
            (Binary::Divide, _) => ("/", true),
            (Binary::Power, _) => ("^", true),
            (Binary::Concat, _) => ("&", true),
            (Binary::Equal, _) => ("=", true),
            (Binary::NotEqual, _) => ("<>", true),
            (Binary::Less, _) => ("<", true),
            (Binary::LessEqual, _) => ("<=", true),
            (Binary::Greater, _) => (">", true),
            (Binary::GreaterEqual, _) => (">=", true),
            (Binary::Range, _) => (":", true),
            (Binary::Intersection, _) if self.native => ("!", false),
            (Binary::Union, _) if self.native => ("~", true),
            (Binary::Intersection, Dialect::Ooxml) => ("", true),
            (Binary::Intersection, Dialect::OpenFormula) => ("!", false),
            (Binary::List, Dialect::Ooxml) if self.native && self.decimal == ',' => (";", true),
            (Binary::Union | Binary::List, Dialect::Ooxml) => (",", true),
            (Binary::Union, Dialect::OpenFormula) => ("~", true),
            (Binary::List, Dialect::OpenFormula) => (";", true),
        };
        if keep_space {
            self.out.push_str(before);
            // Two references with nothing between them are one intersection to the eye.
            if operator == Binary::Intersection && before.is_empty() {
                self.out.push(' ');
            }
        }
        self.out.push_str(text);
    }

    fn name(&mut self, text: &str, defined: bool) {
        if self
            .parameters
            .iter()
            .any(|parameter| parameter.eq_ignore_ascii_case(text))
        {
            let _ = write!(self.out, "_xlpm.{text}");
        } else if !defined && !is_kept_range(text) {
            self.out.push_str(&text.to_lowercase());
        } else if like_cell(text) {
            let _ = write!(self.out, "_{text}");
        } else {
            self.out.push_str(text);
        }
    }

    fn function_name(&mut self, function: &Function) {
        match function {
            Function::Known(internal) if self.native => self.out.push_str(internal),
            Function::Known(internal) => {
                let name = match self.dialect {
                    Dialect::Ooxml => catalog::to_xlsx(internal),
                    Dialect::OpenFormula => catalog::to_ods(internal),
                };
                self.out.push_str(name.unwrap_or(internal));
            }
            // A function that Excel did not know: ODS keeps what it names.
            Function::UserDefined(name) => {
                let (prefix, bare) = name.split_once('.').unwrap_or(("", name));
                match self.dialect {
                    Dialect::Ooxml => {
                        let _ = write!(
                            self.out,
                            "{}.{}",
                            prefix.to_ascii_lowercase(),
                            bare.to_ascii_uppercase()
                        );
                    }
                    Dialect::OpenFormula => self.out.push_str(&bare.to_ascii_uppercase()),
                }
            }
            Function::Unknown(name) => self.out.push_str(&name.to_lowercase()),
        }
    }

    fn call(&mut self, function: &Function, arguments: &[Argument], close_before: &str) {
        let binds = matches!(function, Function::Known(internal) if internal == "LET");
        let outer = self.parameters.len();
        if binds {
            // The names of a `LET` are the arguments in the odd places, but the last.
            for (index, argument) in arguments.iter().enumerate() {
                if index % 2 == 0
                    && index + 1 < arguments.len()
                    && let Kind::Name { text, .. } = &argument.value.kind
                {
                    self.parameters.push(text.clone());
                }
            }
        }
        self.function_name(function);
        self.out.push('(');
        for (index, argument) in arguments.iter().enumerate() {
            self.expression(&argument.value);
            self.out.push_str(&argument.separator_before);
            if index + 1 < arguments.len() {
                self.out.push(self.separator());
            }
        }
        self.out.push_str(close_before);
        // The office adds them when it saves a file, which R1C1 text is not.
        if let Function::Known(internal) = function
            && !self.native
            && self.base.is_none()
        {
            for (index, default) in list_saved_defaults(internal, self.dialect)
                .iter()
                .enumerate()
                .skip(arguments.len())
            {
                if index > 0 {
                    self.out.push(self.separator());
                }
                self.out.push_str(default);
            }
        }
        self.out.push(')');
        self.parameters.truncate(outer);
    }

    fn array(&mut self, rows: &[Vec<(Expr, String)>], close_before: &str) {
        let (columns, line) = match self.dialect {
            Dialect::Ooxml if self.native && self.decimal == ',' => ('.', ';'),
            Dialect::Ooxml => (',', ';'),
            Dialect::OpenFormula => (';', '|'),
        };
        self.out.push('{');
        for (row_index, row) in rows.iter().enumerate() {
            for (item_index, (item, before)) in row.iter().enumerate() {
                // The office writes an item left empty as `#N/A`.
                if matches!(item.kind, Kind::Missing) {
                    self.out.push_str(&item.before);
                    self.out.push_str("#N/A");
                } else {
                    self.expression(item);
                }
                self.out.push_str(before);
                if item_index + 1 < row.len() {
                    self.out.push(columns);
                }
            }
            if row_index + 1 < rows.len() {
                self.out.push(line);
            }
        }
        self.out.push_str(close_before);
        self.out.push('}');
    }

    fn reference(&mut self, reference: &Reference) {
        if self.native {
            let text = open_formula_area(reference, false);
            self.out.push_str(&text);
            return;
        }
        match self.dialect {
            Dialect::Ooxml => {
                if let Some(sheets) = &reference.sheets {
                    self.out.push_str(&sheets_prefix(sheets));
                }
                // XLSX writes a range of one cell as that cell.
                let area = match reference.area {
                    Area::Range(first, last) if first == last => Area::Cell(first),
                    other => other,
                };
                match self.base {
                    Some(base) => self.out.push_str(&r1c1_area(area, base)),
                    None => self.out.push_str(&area_text(area, |part| part, false)),
                }
            }
            Dialect::OpenFormula => {
                self.out.push('[');
                self.out.push_str(&open_formula_area(reference, true));
                self.out.push(']');
            }
        }
    }
}

/// Whether the text of a name that is not defined is a range of ODS kept as it was written, as
/// `$no.A1:A2`, which the office does not put in small letters.
fn is_kept_range(text: &str) -> bool {
    text.contains(':') && text.contains('.') && !text.contains('!')
}

/// Lists the arguments that the office writes in place of those a call leaves out at its end, from
/// the first, in `dialect` (an empty one is written empty): `ROUND(1.5)` is saved `ROUND(1.5,0)` and `SUM()`
/// `SUM(0)` in XLSX, and `WEEKNUM(45000)` is saved with `1` in both formats.
fn list_saved_defaults(internal: &str, dialect: Dialect) -> &'static [&'static str] {
    match (internal, dialect) {
        ("WEEKNUM", _) => &["", "1"],
        ("LOGINV" | "LOGNORMDIST", _) => &["", "0", "1"],
        ("ROUND" | "ROUNDUP" | "ROUNDDOWN", Dialect::Ooxml) => &["", "0"],
        ("IF", Dialect::Ooxml) => &["", "TRUE()"],
        ("SUM" | "PRODUCT", Dialect::Ooxml) => &["0"],
        ("MIN" | "MAX", Dialect::Ooxml) => &["#VALUE!"],
        ("AVERAGE", Dialect::Ooxml) => &["#DIV/0!"],
        ("COUNT", Dialect::Ooxml) => &["\"\""],
        _ => &[],
    }
}

/// The sheets of a reference as XLSX writes them before a `!`, with the `!`.
fn sheets_prefix(sheets: &Sheets) -> String {
    // A range from a sheet to the same sheet is a range of that sheet.
    let last = sheets.last.as_ref().filter(|last| **last != sheets.first);
    let name = match last {
        Some(last) if needs_quotes(&sheets.first) || needs_quotes(last) => {
            format!(
                "'{}:{}'",
                sheets.first.replace('\'', "''"),
                last.replace('\'', "''")
            )
        }
        Some(last) => format!("{}:{}", sheets.first, last),
        // The reference to another document is written without quotes when its sheet needs none.
        None if sheetrs_core::external_sheet(&sheets.first)
            .is_some_and(|(_, sheet)| !needs_quotes(sheet)) =>
        {
            sheets.first.clone()
        }
        None => quoted(&sheets.first),
    };
    format!("{name}!")
}

fn area_text(area: Area, wrap: impl Fn(String) -> String, dotted: bool) -> String {
    let dot = if dotted { "." } else { "" };
    match area {
        Area::Cell(first) => wrap(cell(first)),
        Area::Range(first, last) => format!("{}:{dot}{}", wrap(cell(first)), cell(last)),
        Area::Columns(first, last) => format!("{}:{dot}{}", wrap(column(first)), column(last)),
        Area::Rows(first, last) => format!("{}:{dot}{}", wrap(row(first)), row(last)),
    }
}

/// The inside of the brackets of a reference in ODS.
fn open_formula_area(reference: &Reference, dotted: bool) -> String {
    let prefix = |sheet: &str| match sheetrs_core::linked_sheet(sheet) {
        Some((address, sheet)) => {
            format!("'{}'#${}.", address.replace('\'', "''"), quoted(sheet))
        }
        None => format!("${}.", quoted(sheet)),
    };
    let Some(Sheets {
        first,
        last,
        repeated,
        first_relative,
        last_relative,
    }) = &reference.sheets
    else {
        return if dotted {
            area_text(reference.area, |part| format!(".{part}"), true)
        } else {
            area_text(reference.area, |part| part, false)
        };
    };
    let start = if *first_relative {
        format!("{}.", quoted(first))
    } else {
        prefix(first)
    };
    // A range whose second end named the sheet again names it on both ends.
    let last = last.as_ref().or(repeated.then_some(first));
    let second = |sheet: &str| {
        // The package leaves the `$` out; what the office shows has it.
        if *last_relative && dotted {
            format!("{}.", quoted(sheet))
        } else {
            prefix(sheet)
        }
    };
    match (last, reference.area) {
        (None, area) => area_text(area, |part| format!("{start}{part}"), dotted),
        (Some(last), Area::Cell(only)) => {
            format!("{}{}:{}{}", start, cell(only), second(last), cell(only))
        }
        (Some(last), Area::Range(from, to)) => {
            format!("{}{}:{}{}", start, cell(from), second(last), cell(to))
        }
        (Some(last), Area::Columns(from, to)) => {
            format!("{}{}:{}{}", start, column(from), second(last), column(to))
        }
        (Some(last), Area::Rows(from, to)) => {
            format!("{}{}:{}{}", start, row(from), second(last), row(to))
        }
    }
}

/// The axis in R1C1: `R5` when it is fixed, `R[-1]` or `R` when it is relative to `base`.
fn r1c1_axis(letter: char, axis: AxisRef, base: u32) -> String {
    if axis.absolute {
        return format!("{letter}{}", axis.index + 1);
    }
    match i64::from(axis.index) - i64::from(base) {
        0 => letter.to_string(),
        delta => format!("{letter}[{delta}]"),
    }
}

fn r1c1_cell(cell: Cell, base: CellPos) -> String {
    format!(
        "{}{}",
        r1c1_axis('R', cell.row, base.row),
        r1c1_axis('C', cell.col, base.col)
    )
}

/// The cells of a reference in R1C1, relative to `base`.
fn r1c1_area(area: Area, base: CellPos) -> String {
    match area {
        Area::Cell(cell) => r1c1_cell(cell, base),
        Area::Range(first, last) => {
            format!("{}:{}", r1c1_cell(first, base), r1c1_cell(last, base))
        }
        Area::Columns(first, last) if first == last => r1c1_axis('C', first, base.col),
        Area::Columns(first, last) => format!(
            "{}:{}",
            r1c1_axis('C', first, base.col),
            r1c1_axis('C', last, base.col)
        ),
        Area::Rows(first, last) if first == last => r1c1_axis('R', first, base.row),
        Area::Rows(first, last) => format!(
            "{}:{}",
            r1c1_axis('R', first, base.row),
            r1c1_axis('R', last, base.row)
        ),
    }
}
