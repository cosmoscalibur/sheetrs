//! Reading a formula in the grammar of XLSX or in that of ODS.

use sheetrs_core::{AxisRef, MAX_COLS, MAX_ROWS};

use crate::ast::{Area, Argument, Binary, Cell, Expr, Function, Kind, Reference, Sheets, Unary};
use crate::catalog;
use crate::print::Dialect;

/// A formula that cannot be read.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Error;

/// What the parser needs to know about the workbook the formula is in.
#[derive(Debug, Clone, Copy, Default)]
pub struct Context<'a> {
    /// The defined names, which take the place of a cell reference with the same spelling.
    pub names: &'a [&'a str],
}

const ERRORS: &[&str] = &[
    "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A",
];

struct Parser<'a> {
    chars: Vec<char>,
    at: usize,
    context: Context<'a>,
    dialect: Dialect,
    /// The name in `LibreOffice` of a function, from its name in the grammar being read.
    resolve: fn(&str) -> Option<&'static str>,
}

/// Reads `text`, in the grammar `dialect` and without the leading `=` it may have.
///
/// # Errors
///
/// [`Error`] when the text is not a formula.
pub fn parse(text: &str, dialect: Dialect, context: Context<'_>) -> Result<Expr, Error> {
    let text = text.strip_prefix('=').unwrap_or(text);
    let mut parser = Parser {
        chars: text.chars().collect(),
        at: 0,
        context,
        dialect,
        resolve: match dialect {
            Dialect::Ooxml => catalog::from_xlsx,
            Dialect::OpenFormula => catalog::from_ods,
        },
    };
    let mut expression = parser.expression(0)?;
    // The space before the first part and after the last one has nowhere to be kept, and
    // `LibreOffice` drops it.
    expression.before.clear();
    // The space after the last part has nowhere to be kept, and `LibreOffice` drops it.
    parser.space();
    if parser.at < parser.chars.len() {
        return Err(Error);
    }
    Ok(expression)
}

fn precedence(operator: Binary) -> u8 {
    match operator {
        Binary::Equal
        | Binary::NotEqual
        | Binary::Less
        | Binary::LessEqual
        | Binary::Greater
        | Binary::GreaterEqual => 1,
        Binary::Concat => 2,
        Binary::Add | Binary::Subtract => 3,
        Binary::Multiply | Binary::Divide => 4,
        Binary::Power => 5,
        Binary::Intersection | Binary::Union | Binary::Range => 7,
    }
}

impl Parser<'_> {
    fn peek(&self) -> Option<char> {
        self.chars.get(self.at).copied()
    }

    fn peek_at(&self, offset: usize) -> Option<char> {
        self.chars.get(self.at + offset).copied()
    }

    fn space(&mut self) -> String {
        let start = self.at;
        while self.peek().is_some_and(char::is_whitespace) {
            self.at += 1;
        }
        self.chars[start..self.at].iter().collect()
    }

    fn operator(&self) -> Option<(Binary, usize)> {
        let (first, second) = (self.peek()?, self.peek_at(1));
        Some(match (first, second) {
            ('<', Some('>')) => (Binary::NotEqual, 2),
            ('<', Some('=')) => (Binary::LessEqual, 2),
            ('>', Some('=')) => (Binary::GreaterEqual, 2),
            ('<', _) => (Binary::Less, 1),
            ('>', _) => (Binary::Greater, 1),
            ('=', _) => (Binary::Equal, 1),
            ('&', _) => (Binary::Concat, 1),
            ('+', _) => (Binary::Add, 1),
            ('-', _) => (Binary::Subtract, 1),
            ('*', _) => (Binary::Multiply, 1),
            ('/', _) => (Binary::Divide, 1),
            ('^', _) => (Binary::Power, 1),
            ('!', _) if self.dialect == Dialect::OpenFormula => (Binary::Intersection, 1),
            ('~', _) if self.dialect == Dialect::OpenFormula => (Binary::Union, 1),
            _ => return None,
        })
    }

    /// Whether an operand starts at the current character.
    fn starts_operand(&self) -> bool {
        self.peek().is_some_and(|character| {
            character.is_alphanumeric()
                || matches!(
                    character,
                    '_' | '$' | '\'' | '"' | '(' | '{' | '.' | '#' | '\\'
                )
        })
    }

    fn expression(&mut self, minimum: u8) -> Result<Expr, Error> {
        let mut left = self.unary()?;
        loop {
            let mark = self.at;
            let before = self.space();
            if let Some((operator, length)) = self.operator() {
                let level = precedence(operator);
                if level < minimum {
                    self.at = mark;
                    return Ok(left);
                }
                self.at += length;
                let right = self.expression(level + 1)?;
                left = join(left, operator, before, right);
                continue;
            }
            if self.peek() == Some('%') {
                self.at += 1;
                let outer = std::mem::take(&mut left.before);
                left = Expr {
                    before: outer,
                    kind: Kind::Percent(Box::new(left), before),
                };
                continue;
            }
            // Two operands with space between them are the intersection of two references.
            if self.dialect == Dialect::Ooxml
                && !before.is_empty()
                && self.starts_operand()
                && minimum <= 7
            {
                let right = self.expression(8)?;
                if !can_intersect(&left) || !can_intersect(&right) {
                    return Err(Error);
                }
                left = join(left, Binary::Intersection, before, right);
                continue;
            }
            self.at = mark;
            return Ok(left);
        }
    }

    fn unary(&mut self) -> Result<Expr, Error> {
        let before = self.space();
        let operator = match self.peek() {
            Some('-') => Some(Unary::Negate),
            Some('+') => Some(Unary::Plus),
            _ => None,
        };
        if let Some(operator) = operator {
            self.at += 1;
            let operand = self.unary()?;
            return Ok(Expr {
                before,
                kind: Kind::Unary(operator, Box::new(operand)),
            });
        }
        let mut primary = self.primary()?;
        primary.before = before;
        Ok(primary)
    }

    fn primary(&mut self) -> Result<Expr, Error> {
        let Some(character) = self.peek() else {
            return Err(Error);
        };
        let kind = match character {
            '(' => self.group()?,
            '"' => Kind::Text(self.text()?),
            '{' => self.array()?,
            '#' => self.error_constant()?,
            '[' if self.dialect == Dialect::OpenFormula => self.bracket_reference()?,
            '\'' => self.quoted_sheet_reference()?,
            digit if digit.is_ascii_digit() || digit == '.' => self.number_or_rows()?,
            '$' => self.reference_without_sheet()?,
            letter if letter.is_alphabetic() || letter == '_' => self.word()?,
            _ => return Err(Error),
        };
        Ok(Expr {
            before: String::new(),
            kind,
        })
    }

    fn group(&mut self) -> Result<Kind, Error> {
        self.at += 1;
        let mut inner = self.expression(0)?;
        // A comma inside parentheses that are not a call is a union.
        loop {
            let mark = self.at;
            let before = self.space();
            if self.dialect == Dialect::Ooxml && self.peek() == Some(',') {
                self.at += 1;
                let right = self.expression(0)?;
                inner = join(inner, Binary::Union, before, right);
            } else {
                self.at = mark;
                break;
            }
        }
        let close_before = self.space();
        match self.peek() {
            Some(')') => self.at += 1,
            // `LibreOffice` closes the parentheses that the formula leaves open.
            None => {}
            Some(_) => return Err(Error),
        }
        Ok(Kind::Group(Box::new(inner), close_before))
    }

    fn text(&mut self) -> Result<String, Error> {
        self.at += 1;
        let mut text = String::new();
        loop {
            match self.peek() {
                None => return Err(Error),
                Some('"') if self.peek_at(1) == Some('"') => {
                    text.push('"');
                    self.at += 2;
                }
                Some('"') => {
                    self.at += 1;
                    return Ok(text);
                }
                Some(character) => {
                    text.push(character);
                    self.at += 1;
                }
            }
        }
    }

    fn array(&mut self) -> Result<Kind, Error> {
        self.at += 1;
        let (columns, line) = match self.dialect {
            Dialect::Ooxml => (',', ';'),
            Dialect::OpenFormula => (';', '|'),
        };
        let mut rows = vec![Vec::new()];
        loop {
            let item = self.expression(0)?;
            let before = self.space();
            let row = rows.last_mut().ok_or(Error)?;
            match self.peek() {
                Some(character) if character == columns => {
                    self.at += 1;
                    row.push((item, before));
                }
                Some(character) if character == line => {
                    self.at += 1;
                    row.push((item, before));
                    rows.push(Vec::new());
                }
                Some('}') => {
                    self.at += 1;
                    row.push((item, String::new()));
                    return Ok(Kind::Array(rows, before));
                }
                _ => return Err(Error),
            }
        }
    }

    fn error_constant(&mut self) -> Result<Kind, Error> {
        let rest: String = self.chars[self.at..].iter().take(8).collect();
        let upper = rest.to_ascii_uppercase();
        let found = ERRORS
            .iter()
            .find(|name| upper.starts_with(*name))
            .ok_or(Error)?;
        self.at += found.chars().count();
        Ok(Kind::Error((*found).to_owned()))
    }

    fn quoted_name(&mut self) -> Result<String, Error> {
        self.at += 1;
        let mut name = String::new();
        loop {
            match self.peek() {
                None => return Err(Error),
                Some('\'') if self.peek_at(1) == Some('\'') => {
                    name.push('\'');
                    self.at += 2;
                }
                Some('\'') => {
                    self.at += 1;
                    return Ok(name);
                }
                Some(character) => {
                    name.push(character);
                    self.at += 1;
                }
            }
        }
    }

    fn quoted_sheet_reference(&mut self) -> Result<Kind, Error> {
        let name = self.quoted_name()?;
        // `'a.b':Hoja1!A1` is a run of sheets whose first name is quoted.
        if self.peek() == Some(':') {
            self.at += 1;
            let last = self.sheet_name()?;
            if self.peek() != Some('!') {
                return Err(Error);
            }
            self.at += 1;
            return self.sheet_target(Sheets {
                first: name,
                last: Some(last),
            });
        }
        if self.peek() != Some('!') {
            return Err(Error);
        }
        self.at += 1;
        let sheets = match name.split_once(':') {
            Some((first, last)) => Sheets {
                first: first.to_owned(),
                last: Some(last.to_owned()),
            },
            None => Sheets {
                first: name,
                last: None,
            },
        };
        self.sheet_target(sheets)
    }

    /// What follows a sheet name and its `!`: a reference or the error that stands for one.
    fn sheet_target(&mut self, sheets: Sheets) -> Result<Kind, Error> {
        if self.peek() == Some('#') {
            return match self.error_constant()? {
                Kind::Error(text) if text == "#REF!" => Ok(Kind::ReferenceError),
                _ => Err(Error),
            };
        }
        let area = self.area()?;
        // `S1!A1:'Hoja 2'!B2` is a range from a cell of one sheet to a cell of another.
        if let (Area::Cell(first), None, Some(':')) = (area, &sheets.last, self.peek()) {
            let mark = self.at;
            self.at += 1;
            if let Some((last, second)) = self.second_sheet_cell() {
                return Ok(Kind::Reference(Reference {
                    sheets: Some(Sheets {
                        first: sheets.first,
                        last: Some(last),
                    }),
                    area: Area::Range(first, second),
                }));
            }
            self.at = mark;
        }
        Ok(Kind::Reference(Reference {
            sheets: Some(sheets),
            area,
        }))
    }

    /// A sheet name, quoted or not.
    fn sheet_name(&mut self) -> Result<String, Error> {
        if self.peek() == Some('\'') {
            return self.quoted_name();
        }
        let start = self.at;
        while self
            .peek()
            .is_some_and(|c| c.is_alphanumeric() || matches!(c, '_' | '.'))
        {
            self.at += 1;
        }
        if start == self.at {
            return Err(Error);
        }
        Ok(self.chars[start..self.at].iter().collect())
    }

    /// A sheet name, its `!` and a cell: the end of a range that crosses sheets.
    fn second_sheet_cell(&mut self) -> Option<(String, Cell)> {
        let name = if self.peek() == Some('\'') {
            self.quoted_name().ok()?
        } else {
            let start = self.at;
            while self
                .peek()
                .is_some_and(|c| c.is_alphanumeric() || matches!(c, '_' | '.'))
            {
                self.at += 1;
            }
            self.chars[start..self.at].iter().collect()
        };
        if self.peek() != Some('!') {
            return None;
        }
        self.at += 1;
        self.cell().map(|cell| (name, cell))
    }

    /// A reference in brackets, as ODS writes it: `[.A1]`, `[$'Sheet'.A1:.B2]`, `[#REF!]`.
    fn bracket_reference(&mut self) -> Result<Kind, Error> {
        self.at += 1;
        if self.peek() == Some('#') {
            let error = self.error_constant()?;
            if self.peek() != Some(']') {
                return Err(Error);
            }
            self.at += 1;
            return match error {
                Kind::Error(text) if text == "#REF!" => Ok(Kind::ReferenceError),
                _ => Err(Error),
            };
        }
        let first_sheet = self.sheet_prefix()?;
        let first = self.area_part()?;
        let mut last_sheet = None;
        let mut second = None;
        if self.peek() == Some(':') {
            self.at += 1;
            last_sheet = self.sheet_prefix()?;
            second = Some(self.area_part()?);
        }
        if self.peek() != Some(']') {
            return Err(Error);
        }
        self.at += 1;
        let area = match (first, second) {
            (Part::Cell(cell), None) => Area::Cell(cell),
            (Part::Cell(from), Some(Part::Cell(to))) => Area::Range(from, to),
            (Part::Column(from), Some(Part::Column(to))) => Area::Columns(from, to),
            (Part::Row(from), Some(Part::Row(to))) => Area::Rows(from, to),
            _ => return Err(Error),
        };
        // A reference to one sheet repeats its name on the second part only if it spans sheets.
        let sheets = first_sheet.map(|first| Sheets {
            last: last_sheet.filter(|last| *last != first),
            first,
        });
        let area = match (&sheets, area) {
            // A single cell that spans sheets is `A1:A1` across them.
            (Some(Sheets { last: Some(_), .. }), Area::Range(from, to)) if from == to => {
                Area::Cell(from)
            }
            (_, area) => area,
        };
        Ok(Kind::Reference(Reference { sheets, area }))
    }

    /// The `$'Sheet'.` before a cell in brackets, or the lone `.` of the sheet of the formula.
    fn sheet_prefix(&mut self) -> Result<Option<String>, Error> {
        if self.peek() == Some('.') {
            self.at += 1;
            return Ok(None);
        }
        if self.peek() == Some('$') {
            self.at += 1;
        }
        let name = if self.peek() == Some('\'') {
            self.quoted_name()?
        } else {
            let start = self.at;
            while self
                .peek()
                .is_some_and(|c| c.is_alphanumeric() || matches!(c, '_'))
            {
                self.at += 1;
            }
            self.chars[start..self.at].iter().collect()
        };
        if self.peek() != Some('.') {
            return Err(Error);
        }
        self.at += 1;
        Ok(Some(name))
    }

    fn area_part(&mut self) -> Result<Part, Error> {
        if let Some(cell) = self.cell() {
            return Ok(Part::Cell(cell));
        }
        let mark = self.at;
        if let Some(column) = self.axis_column() {
            return Ok(Part::Column(column));
        }
        self.at = mark;
        self.axis_row().map(Part::Row).ok_or(Error)
    }

    fn reference_without_sheet(&mut self) -> Result<Kind, Error> {
        let area = self.area()?;
        Ok(Kind::Reference(Reference { sheets: None, area }))
    }

    fn number_or_rows(&mut self) -> Result<Kind, Error> {
        // `1:1` is a range of rows.
        let mark = self.at;
        if let Ok(area) = self.row_range() {
            return Ok(Kind::Reference(Reference { sheets: None, area }));
        }
        self.at = mark;
        self.number()
    }

    fn number(&mut self) -> Result<Kind, Error> {
        let start = self.at;
        while self.peek().is_some_and(|c| c.is_ascii_digit()) {
            self.at += 1;
        }
        if self.peek() == Some('.') {
            self.at += 1;
            while self.peek().is_some_and(|c| c.is_ascii_digit()) {
                self.at += 1;
            }
        }
        if matches!(self.peek(), Some('E' | 'e')) {
            let mark = self.at;
            self.at += 1;
            if matches!(self.peek(), Some('+' | '-')) {
                self.at += 1;
            }
            if self.peek().is_some_and(|c| c.is_ascii_digit()) {
                while self.peek().is_some_and(|c| c.is_ascii_digit()) {
                    self.at += 1;
                }
            } else {
                self.at = mark;
            }
        }
        let text: String = self.chars[start..self.at].iter().collect();
        text.parse::<f64>().map(Kind::Number).map_err(|_| Error)
    }

    fn word(&mut self) -> Result<Kind, Error> {
        let start = self.at;
        while self
            .peek()
            .is_some_and(|c| c.is_alphanumeric() || matches!(c, '_' | '.'))
        {
            self.at += 1;
        }
        let word: String = self.chars[start..self.at].iter().collect();
        // A function may be followed by spaces before its parenthesis.
        let after_word = self.at;
        let gap = self.space();
        if self.peek() == Some('(') && !gap.is_empty() {
            return self.call(word);
        }
        self.at = after_word;
        match self.peek() {
            Some('(') => return self.call(word),
            Some('!') => {
                self.at += 1;
                let sheets = Sheets {
                    first: word,
                    last: None,
                };
                return self.sheet_target(sheets);
            }
            Some(':') => {
                // `S1:'Hoja 2'!A1` is a run of sheets.
                let mark = self.at;
                self.at += 1;
                let last = if self.peek() == Some('\'') {
                    self.quoted_name().ok()
                } else {
                    let from = self.at;
                    while self
                        .peek()
                        .is_some_and(|c| c.is_alphanumeric() || matches!(c, '_' | '.'))
                    {
                        self.at += 1;
                    }
                    Some(self.chars[from..self.at].iter().collect::<String>())
                };
                if let (Some(last), Some('!')) = (last, self.peek()) {
                    self.at += 1;
                    let sheets = Sheets {
                        first: word,
                        last: Some(last),
                    };
                    return self.sheet_target(sheets);
                }
                self.at = mark;
            }
            _ => {}
        }
        let length = word.chars().count();
        let word = word
            .strip_prefix("_xlpm.")
            .map_or(word.clone(), str::to_owned);
        let lower = word.to_ascii_lowercase();
        let defined = self
            .context
            .names
            .iter()
            .any(|name| name.eq_ignore_ascii_case(&word));
        if !defined {
            if lower == "true" || lower == "false" {
                return Ok(Kind::Boolean(lower == "true"));
            }
            if word == "INF" {
                return Ok(Kind::Number(f64::INFINITY));
            }
            self.at = start;
            if let Ok(area) = self.area() {
                return Ok(Kind::Reference(Reference { sheets: None, area }));
            }
            self.at = start + length;
        }
        Ok(Kind::Name {
            text: word,
            defined,
        })
    }

    fn argument_separator(&self) -> char {
        match self.dialect {
            Dialect::Ooxml => ',',
            Dialect::OpenFormula => ';',
        }
    }

    fn call(&mut self, name: String) -> Result<Kind, Error> {
        self.at += 1;
        let function = if name.to_ascii_lowercase().starts_with("_xludf.") {
            Function::UserDefined(name)
        } else if let Some(internal) = (self.resolve)(&name) {
            Function::Known(internal.to_owned())
        } else if self.dialect == Dialect::OpenFormula && !name.chars().any(char::is_lowercase) {
            // A name in upper case that ODS does not know is a function the workbook was
            // saved with that XLSX did not know.
            Function::UserDefined(format!("_xludf.{name}"))
        } else {
            Function::Unknown(name)
        };
        let separator = self.argument_separator();
        let mut arguments = Vec::new();
        loop {
            let before = self.space();
            let value = match self.peek() {
                Some(')') | None => Expr {
                    before,
                    kind: Kind::Missing,
                },
                Some(character) if character == separator => Expr {
                    before,
                    kind: Kind::Missing,
                },
                Some(_) => {
                    self.at -= before.chars().count();
                    self.expression(0)?
                }
            };
            let separator_before = self.space();
            match self.peek() {
                Some(character) if character == separator => {
                    self.at += 1;
                    arguments.push(Argument {
                        value,
                        separator_before,
                    });
                }
                Some(')') => {
                    self.at += 1;
                    // A call with no arguments has one empty argument that is not written.
                    if !(arguments.is_empty() && matches!(value.kind, Kind::Missing)) {
                        arguments.push(Argument {
                            value,
                            separator_before: String::new(),
                        });
                    }
                    return Ok(Kind::Call {
                        function,
                        arguments,
                        close_before: separator_before,
                    });
                }
                _ => return Err(Error),
            }
        }
    }

    // References.

    fn axis_column(&mut self) -> Option<AxisRef> {
        let absolute = self.peek() == Some('$');
        let mark = self.at;
        if absolute {
            self.at += 1;
        }
        let start = self.at;
        while self.peek().is_some_and(|c| c.is_ascii_alphabetic()) {
            self.at += 1;
        }
        let letters: String = self.chars[start..self.at].iter().collect();
        let number = letters.bytes().try_fold(0_u32, |number, letter| {
            number
                .checked_mul(26)?
                .checked_add(u32::from(letter.to_ascii_uppercase() - b'A') + 1)
        });
        match number {
            Some(number) if (1..=MAX_COLS).contains(&number) && !letters.is_empty() => {
                Some(AxisRef {
                    index: number - 1,
                    absolute,
                })
            }
            _ => {
                self.at = mark;
                None
            }
        }
    }

    fn axis_row(&mut self) -> Option<AxisRef> {
        let absolute = self.peek() == Some('$');
        let mark = self.at;
        if absolute {
            self.at += 1;
        }
        let start = self.at;
        while self.peek().is_some_and(|c| c.is_ascii_digit()) {
            self.at += 1;
        }
        let digits: String = self.chars[start..self.at].iter().collect();
        match digits.parse::<u32>() {
            Ok(number) if (1..=MAX_ROWS).contains(&number) => Some(AxisRef {
                index: number - 1,
                absolute,
            }),
            _ => {
                self.at = mark;
                None
            }
        }
    }

    fn cell(&mut self) -> Option<Cell> {
        let mark = self.at;
        let col = self.axis_column()?;
        let Some(row) = self.axis_row() else {
            self.at = mark;
            return None;
        };
        // A cell is not followed by more of a word.
        if self
            .peek()
            .is_some_and(|c| c.is_alphanumeric() || matches!(c, '_' | '.'))
        {
            self.at = mark;
            return None;
        }
        Some(Cell { col, row })
    }

    fn row_range(&mut self) -> Result<Area, Error> {
        let first = self.axis_row().ok_or(Error)?;
        if self.peek() != Some(':') {
            return Err(Error);
        }
        self.at += 1;
        let last = self.axis_row().ok_or(Error)?;
        Ok(Area::Rows(first, last))
    }

    fn area(&mut self) -> Result<Area, Error> {
        let mark = self.at;
        if let Some(first) = self.cell() {
            let mut last = None;
            // `A1:B1:C1` is the range that holds all of its cells.
            while self.peek() == Some(':') {
                let colon = self.at;
                self.at += 1;
                if let Some(next) = self.cell() {
                    last = Some(last.map_or(next, |previous| spanning(previous, next)));
                } else {
                    self.at = colon;
                    break;
                }
            }
            return Ok(match last {
                Some(last) => Area::Range(first, last),
                None => Area::Cell(first),
            });
        }
        self.at = mark;
        if let Some(first) = self.axis_column()
            && self.peek() == Some(':')
        {
            self.at += 1;
            if let Some(last) = self.axis_column() {
                return Ok(Area::Columns(first, last));
            }
        }
        self.at = mark;
        self.row_range()
    }
}

/// Whether the operand can be one side of an intersection: a reference, or something that can
/// stand for one.
fn can_intersect(operand: &Expr) -> bool {
    !matches!(
        operand.kind,
        Kind::Number(_)
            | Kind::Text(_)
            | Kind::Boolean(_)
            | Kind::Error(_)
            | Kind::Array(..)
            | Kind::Missing
    )
}

/// The cell at the far corner of the rectangle that has both cells in it, away from `from`.
fn spanning(from: Cell, to: Cell) -> Cell {
    let far = |a: AxisRef, b: AxisRef| if b.index > a.index { b } else { a };
    Cell {
        col: far(from.col, to.col),
        row: far(from.row, to.row),
    }
}

/// One end of a reference in brackets.
enum Part {
    Cell(Cell),
    Column(AxisRef),
    Row(AxisRef),
}

/// Joins two operands; the space before the left one becomes that of the whole.
fn join(mut left: Expr, operator: Binary, operator_before: String, right: Expr) -> Expr {
    let before = std::mem::take(&mut left.before);
    Expr {
        before,
        kind: Kind::Binary {
            left: Box::new(left),
            operator,
            operator_before,
            right: Box::new(right),
        },
    }
}
