//! Reading a formula in the grammar of XLSX or in that of ODS.

use sheetrs_core::{AxisRef, CellPos, MAX_COLS, MAX_ROWS};

use crate::ast::{
    Area, Argument, Binary, Cell, Expr, Function, Kind, Link, Reference, Sheets, Sign, Unary,
};
use crate::catalog;
use crate::print::Dialect;

/// A formula that cannot be read.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Error;

impl std::fmt::Display for Error {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str("the text is not a formula")
    }
}

impl std::error::Error for Error {}

/// What the parser needs to know about the workbook the formula is in.
#[derive(Debug, Clone, Copy, Default)]
pub struct Context<'a> {
    /// The defined names, which take the place of a cell reference with the same spelling.
    pub names: &'a [&'a str],
    /// The sheets of the workbook. A run of sheets with an end that is not one of them is a name
    /// that is not found (`nosuch:S1!A1`); with `None` every run is read as one.
    pub sheets: Option<&'a [&'a str]>,
}

/// Whether `character` goes on a name or a function: a letter, a digit, `_`, `.`, and the middle
/// dot and the combining accents that the oracle reads in a name.
#[must_use]
pub fn continues_name(character: char) -> bool {
    character.is_alphanumeric() || matches!(character, '_' | '.' | '\u{b7}' | '\u{300}'..='\u{36f}')
}

const ERRORS: &[&str] = &[
    "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A",
];

/// The most parentheses, of groups and calls, that the office reads one inside another.
pub(crate) const MAX_NESTING: usize = 98;

/// The most tokens of a formula that the office reads; see [`tokens_after`].
const MAX_TOKENS: usize = 8191;

/// The most arguments of a call that the office reads.
const MAX_ARGUMENTS: usize = 255;

struct Parser<'a> {
    /// The parentheses that are open where the parser is.
    nesting: usize,
    /// The inline arrays that are open where the parser is.
    arrays: usize,
    chars: Vec<char>,
    at: usize,
    context: Context<'a>,
    dialect: Dialect,
    /// Whether `~` is the union of references, as in `OpenFormula` and in what is typed.
    tilde: bool,
    /// The cell the formula is in, when its references are written relative to it (R1C1).
    base: Option<CellPos>,
    /// The name in `LibreOffice` of a function, from its name in the grammar being read.
    resolve: fn(&str) -> Option<&'static str>,
}

/// Reads `text`, in the grammar `dialect` and without the leading `=` it may have.
///
/// # Errors
///
/// [`Error`] when the text is not a formula.
pub fn parse(text: &str, dialect: Dialect, context: Context<'_>) -> Result<Expr, Error> {
    parse_at(text, dialect, context, None)
}

/// Reads `text` like [`parse`]; with a `base`, a reference may be written in R1C1 (`R[-1]C[2]`)
/// relative to that cell, as the formula of that cell.
///
/// # Errors
///
/// [`Error`] when the text is not a formula.
pub fn parse_at(
    text: &str,
    dialect: Dialect,
    context: Context<'_>,
    base: Option<CellPos>,
) -> Result<Expr, Error> {
    parse_in(text, dialect, context, base, false)
}

/// Reads `text` as a formula typed into a cell: that of XLSX, in which `~` is also the union of
/// its operands.
///
/// # Errors
///
/// [`Error`] when the text is not a formula.
pub fn parse_typed(text: &str, context: Context<'_>) -> Result<Expr, Error> {
    let mut parser = parser(text, Dialect::Ooxml, context, None);
    parser.tilde = true;
    let expression = parser.finish(false)?;
    if tokens_after(0, &expression, Dialect::Ooxml) > MAX_TOKENS {
        return Err(Error);
    }
    Ok(expression)
}

/// Reads the expression of a name like [`parse`]; the parts of a name may be separated by the
/// separator of arguments outside any parentheses (`S1!A1,S1!B1`), which the oracle keeps.
///
/// # Errors
///
/// [`Error`] when the text is not an expression.
pub(crate) fn parse_list(
    text: &str,
    dialect: Dialect,
    context: Context<'_>,
) -> Result<Expr, Error> {
    parse_in(text, dialect, context, None, true)
}

fn parse_in(
    text: &str,
    dialect: Dialect,
    context: Context<'_>,
    base: Option<CellPos>,
    list: bool,
) -> Result<Expr, Error> {
    let expression = read(text, dialect, context, base, list)?;
    if tokens_after(0, &expression, dialect) > MAX_TOKENS {
        return Err(Error);
    }
    Ok(expression)
}

/// Whether `text`, with the parentheses that it leaves open closed, is a formula that has more
/// tokens than the office reads; one that ends in an operator is counted up to it.
pub(crate) fn is_too_long(text: &str, dialect: Dialect) -> bool {
    let tokens = |text: &str| {
        let closed = crate::restore::close_brackets(text);
        let text = closed.as_deref().unwrap_or(text);
        read(text, dialect, Context::default(), None, false)
            .map(|expression| tokens_after(0, &expression, dialect))
    };
    match tokens(text) {
        Ok(count) => count > MAX_TOKENS,
        // The operand that is added to read it is not one of its tokens.
        Err(Error) => tokens(&format!("{text}1")).is_ok_and(|count| count > MAX_TOKENS + 1),
    }
}

/// The tokens of a formula up to the end of `expression`, when there are `before` of them ahead of
/// it, as the office counts them: one for each operand, operator, parenthesis, separator, empty
/// argument and run of spaces, and three for `TRUE` and `FALSE` in the grammar of XLSX, which are
/// calls there. An inline array is one token, and its braces, items and separators have to fit
/// while it is read. A call with more arguments than the office reads counts as more tokens than it
/// reads.
fn tokens_after(before: usize, expression: &Expr, dialect: Dialect) -> usize {
    let space = |text: &str| usize::from(!text.is_empty());
    let after = |before: usize, inner: &Expr| tokens_after(before, inner, dialect);
    let before = before + space(&expression.before);
    match &expression.kind {
        Kind::Number(_)
        | Kind::Text(_)
        | Kind::Error(_)
        | Kind::Reference(_)
        | Kind::ReferenceError(_)
        | Kind::TableReference { .. }
        | Kind::Name { .. }
        | Kind::Missing => before + 1,
        Kind::Boolean(_) => before + if dialect == Dialect::Ooxml { 3 } else { 1 },
        Kind::Call { arguments, .. } if arguments.len() > MAX_ARGUMENTS => MAX_TOKENS + 2,
        Kind::Call {
            arguments,
            close_before,
            spaced,
            ..
        } => {
            let before = before + usize::from(*spaced);
            // The name and the opening parenthesis, the arguments and the separators between them.
            let inside = arguments.iter().fold(before + 2, |count, argument| {
                after(count, &argument.value) + space(&argument.separator_before) + 1
            });
            // The last argument has no separator, and the parenthesis closes.
            inside + space(close_before) + usize::from(arguments.is_empty())
        }
        Kind::Unary(signs, operand) => {
            let signs: usize = signs.iter().map(|sign| 1 + space(&sign.before)).sum();
            after(before + signs, operand)
        }
        Kind::Percent(operand, signs) => {
            let signs: usize = signs.iter().map(|before| 1 + space(before)).sum();
            after(before, operand) + signs
        }
        Kind::Chain { first, links } => links.iter().fold(after(before, first), |count, link| {
            // In XLSX the space between two references is the operator itself.
            let is_the_space = link.operator == Binary::Intersection && dialect == Dialect::Ooxml;
            let gap = if is_the_space {
                0
            } else {
                space(&link.operator_before)
            };
            after(count + gap + 1, &link.operand)
        }),
        Kind::Group(inner, close_before) => after(before + 1, inner) + space(close_before) + 1,
        Kind::Array(rows, close_before) => {
            // The braces, and each item with the separator that follows it but the last one.
            let read = rows
                .iter()
                .flatten()
                .fold(before + 1, |count, (item, gap)| {
                    after(count, item) + space(gap) + 1
                })
                + space(close_before);
            if read > MAX_TOKENS { read } else { before + 1 }
        }
    }
}

/// Reads an expression, of any length.
fn read(
    text: &str,
    dialect: Dialect,
    context: Context<'_>,
    base: Option<CellPos>,
    list: bool,
) -> Result<Expr, Error> {
    parser(text, dialect, context, base).finish(list)
}

/// The parser of `text`, without the leading `=` it may have.
fn parser<'a>(
    text: &str,
    dialect: Dialect,
    context: Context<'a>,
    base: Option<CellPos>,
) -> Parser<'a> {
    let text = text.strip_prefix('=').unwrap_or(text);
    Parser {
        nesting: 0,
        arrays: 0,
        base,
        chars: text.chars().collect(),
        at: 0,
        context,
        dialect,
        tilde: dialect == Dialect::OpenFormula,
        resolve: match dialect {
            Dialect::Ooxml => catalog::from_xlsx,
            Dialect::OpenFormula => catalog::from_ods,
        },
    }
}

impl Parser<'_> {
    /// Reads the whole of the text, with `list` a list of expressions.
    fn finish(mut self, list: bool) -> Result<Expr, Error> {
        let mut expression = self.expression(0)?;
        while list && self.peek() == Some(self.argument_separator()) {
            self.at += 1;
            let right = self.expression(0)?;
            expression = join(expression, Binary::List, String::new(), right);
        }
        // The space before the first part and after the last one has nowhere to be kept, and
        // `LibreOffice` drops it.
        expression.before.clear();
        self.space();
        if self.at < self.chars.len() {
            return Err(Error);
        }
        Ok(expression)
    }
}

/// Whether `expression` can be the left side of a union written with the separator of arguments:
/// a reference, a name, `OFFSET`, `INDIRECT` or an operation on references.
fn starts_a_union(expression: &Expr) -> bool {
    match &expression.kind {
        Kind::Call {
            function: Function::Known(name),
            ..
        } => matches!(name.as_str(), "OFFSET" | "INDIRECT"),
        Kind::Chain { links, .. } => links.iter().all(|link| {
            matches!(
                link.operator,
                Binary::Range | Binary::Intersection | Binary::Union
            )
        }),
        Kind::Group(inner, _) => starts_a_union(inner),
        _ => joins_a_union(expression),
    }
}

/// Whether `expression` can be the right side of such a union: a reference or a name, a range or
/// an intersection that starts with one (where `OFFSET` and `INDIRECT` may follow), also in
/// parentheses.
fn joins_a_union(expression: &Expr) -> bool {
    match &expression.kind {
        Kind::Reference(_) | Kind::TableReference { .. } | Kind::Name { .. } => true,
        Kind::Chain { first, links } => {
            joins_a_union(first)
                && links.iter().all(|link| {
                    matches!(link.operator, Binary::Range | Binary::Intersection)
                        && starts_a_union(&link.operand)
                })
        }
        Kind::Group(inner, _) => joins_a_union(inner),
        _ => false,
    }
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
        Binary::List => 0,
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
        if self.at == start {
            return String::new();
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
            ('~', _) if self.tilde => (Binary::Union, 1),
            (':', _) => (Binary::Range, 1),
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
                || (character == '[' && self.dialect == Dialect::OpenFormula)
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
                if operator == Binary::Range && !can_range(&left, &right) {
                    return Err(Error);
                }
                left = join(left, operator, before, right);
                continue;
            }
            if self.peek() == Some('%') {
                self.at += 1;
                left = percent(left, before);
                continue;
            }
            // Two operands with space between them are the intersection of two references in XLSX.
            // ODS writes `!` for that and keeps the space of an intersection with a number or an
            // error, which is a missing operator.
            if !before.is_empty() && self.starts_operand() && minimum <= 7 {
                let right = self.expression(8)?;
                let read = match self.dialect {
                    Dialect::Ooxml => can_intersect(&left) && can_intersect(&right),
                    Dialect::OpenFormula => left.is_number_or_error() || right.is_number_or_error(),
                };
                if !read {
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
        let mut signs: Vec<Sign> = Vec::new();
        let mut space = String::new();
        loop {
            let operator = match self.peek() {
                Some('-') => Unary::Negate,
                Some('+') => Unary::Plus,
                _ => break,
            };
            self.at += 1;
            signs.push(Sign {
                operator,
                before: std::mem::take(&mut space),
            });
            space = self.space();
        }
        let mut primary = self.primary()?;
        if signs.is_empty() {
            primary.before = before;
            return Ok(primary);
        }
        primary.before = space;
        Ok(Expr {
            before,
            kind: Kind::Unary(signs, Box::new(primary)),
        })
    }

    fn primary(&mut self) -> Result<Expr, Error> {
        let Some(character) = self.peek() else {
            return Err(Error);
        };
        if self.base.is_some() && matches!(character, 'R' | 'r' | 'C' | 'c') {
            let mark = self.at;
            if let Some(area) = self.r1c1_area() {
                return Ok(Expr {
                    before: String::new(),
                    kind: Kind::Reference(Reference { sheets: None, area }),
                });
            }
            self.at = mark;
            if let Some(kind) = self.r1c1_outside() {
                return Ok(Expr {
                    before: String::new(),
                    kind,
                });
            }
        }
        if self.dialect == Dialect::OpenFormula
            && let Some(kind) = self.kept_range()
        {
            return Ok(Expr {
                before: String::new(),
                kind,
            });
        }
        let kind = match character {
            '(' => self.group()?,
            '"' => Kind::Text(self.text()?),
            '{' => self.array()?,
            '#' => self.bare_error()?,
            '[' if self.dialect == Dialect::OpenFormula => self.bracket_reference()?,
            '\'' => self.quoted_sheet_reference()?,
            '[' => self.external_reference()?,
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

    /// A range of ODS without brackets that names a sheet that is not there, as `$no.A1:A2`:
    /// what a bracket range of such a sheet is saved as.
    fn kept_range(&mut self) -> Option<Kind> {
        let (colon, first) = kept_end(&self.chars, self.at)?;
        if self.chars.get(colon) != Some(&':') {
            return None;
        }
        let (end, second) = kept_end(&self.chars, colon + 1)?;
        let goes_on = |next: &char| continues_name(*next) || *next == '(';
        // `tax.q1:tax.q4` is a range of two names that are defined.
        let is_defined = |end: &[char]| {
            let end: String = end.iter().collect();
            self.context
                .names
                .iter()
                .any(|name| sheetrs_core::is_same_name(name, &end))
        };
        if is_defined(&self.chars[self.at..colon]) || is_defined(&self.chars[colon + 1..end]) {
            return None;
        }
        let unknown = [first, second]
            .into_iter()
            .flatten()
            .any(|sheet| !self.is_sheet(&sheet));
        if !unknown || self.chars.get(end).is_some_and(goes_on) {
            return None;
        }
        let text = self.chars[self.at..end].iter().collect();
        self.at = end;
        Some(Kind::Name {
            text,
            defined: false,
        })
    }

    /// `[1]Data!A1`, the reference of Office Open XML to the cells of another document, whose
    /// sheet is kept with the number of the document before its name.
    fn external_reference(&mut self) -> Result<Kind, Error> {
        let start = self.at;
        while self.peek().is_some_and(|c| c != '!') {
            self.at += 1;
        }
        let first: String = self.chars[start..self.at].iter().collect();
        // `[1]!total` is a name of the other document, which nothing defines here.
        if sheetrs_core::external_sheet(&first).is_some_and(|(_, sheet)| sheet.is_empty())
            && self.peek() == Some('!')
        {
            self.at += 1;
            let name = self.at;
            while self.peek().is_some_and(continues_name) {
                self.at += 1;
            }
            return if self.at == name {
                Err(Error)
            } else {
                Ok(Kind::Name {
                    text: self.chars[start..self.at].iter().collect(),
                    defined: false,
                })
            };
        }
        let plain = sheetrs_core::external_sheet(&first).is_some_and(|(_, sheet)| {
            !sheet.is_empty()
                && sheet
                    .chars()
                    .all(|c| c.is_alphanumeric() || matches!(c, '_' | '.'))
        });
        if !plain || self.peek() != Some('!') {
            return Err(Error);
        }
        self.at += 1;
        let area = self.area()?;
        Ok(Kind::Reference(Reference {
            sheets: Some(Sheets {
                first,
                last: None,
                repeated: false,
                first_relative: false,
                last_relative: false,
            }),
            area,
        }))
    }

    /// The `[-1]`, the digits or nothing that follows `R` or `C` in R1C1, as an axis; `None` when
    /// the text there is not one.
    fn r1c1_axis(&mut self, base: u32, limit: u32) -> Option<AxisRef> {
        let relative = |delta: i64| {
            let index = i64::from(base) + delta;
            u32::try_from(index)
                .ok()
                .filter(|index| *index < limit)
                .map(|index| AxisRef {
                    index,
                    absolute: false,
                })
        };
        match self.peek() {
            Some('[') => {
                let start = self.at + 1;
                let mut end = start;
                while self
                    .chars
                    .get(end)
                    .is_some_and(|c| c.is_ascii_digit() || *c == '-' || *c == '+')
                {
                    end += 1;
                }
                if self.chars.get(end) != Some(&']') {
                    return None;
                }
                let delta: i64 = self.chars[start..end]
                    .iter()
                    .collect::<String>()
                    .parse()
                    .ok()?;
                self.at = end + 1;
                relative(delta)
            }
            Some(digit) if digit.is_ascii_digit() => {
                let start = self.at;
                while self.peek().is_some_and(|c| c.is_ascii_digit()) {
                    self.at += 1;
                }
                let number: u32 = self.chars[start..self.at]
                    .iter()
                    .collect::<String>()
                    .parse()
                    .ok()?;
                (1..=limit).contains(&number).then(|| AxisRef {
                    index: number - 1,
                    absolute: true,
                })
            }
            _ => relative(0),
        }
    }

    /// A reference in R1C1 whose shift or number leaves the sheet (`R[-10]C` from `D5`): the
    /// oracle reads it as one name that is not found. The text is not a name when an axis that is
    /// inside the sheet follows an axis that is outside, or when it runs into a longer word.
    fn r1c1_outside(&mut self) -> Option<Kind> {
        let base = self.base?;
        let start = self.at;
        let mut outside = false;
        let mut inside_after_outside = false;
        for (letter, base, limit) in [('R', base.row, MAX_ROWS), ('C', base.col, MAX_COLS)] {
            if !self.peek().is_some_and(|c| c.eq_ignore_ascii_case(&letter)) {
                continue;
            }
            self.at += 1;
            let from = self.at;
            let bracketed = self.peek() == Some('[');
            if bracketed {
                self.at += 1;
            }
            while self
                .peek()
                .is_some_and(|c| c.is_ascii_digit() || (bracketed && matches!(c, '-' | '+')))
            {
                self.at += 1;
            }
            if bracketed && self.peek() != Some(']') {
                self.at = start;
                return None;
            }
            if bracketed {
                self.at += 1;
            }
            let digits: String = self.chars[from..self.at]
                .iter()
                .filter(|c| !matches!(c, '[' | ']'))
                .collect();
            let value: Option<i64> = digits.parse().ok();
            let within = match (bracketed, value) {
                (true, Some(delta)) => (0..i64::from(limit)).contains(&(i64::from(base) + delta)),
                (false, _) if digits.is_empty() => true,
                (false, Some(number)) => (1..=i64::from(limit)).contains(&number),
                (_, None) => false,
            };
            if within && !bracketed && !digits.is_empty() && outside {
                inside_after_outside = true;
            }
            outside |= !within;
        }
        let runs_into_word = self
            .peek()
            .is_some_and(|c| c.is_alphanumeric() || matches!(c, '_' | '.' | '(' | ':'));
        if self.at == start || !outside || inside_after_outside || runs_into_word {
            self.at = start;
            return None;
        }
        Some(Kind::Name {
            text: self.chars[start..self.at].iter().collect(),
            defined: false,
        })
    }

    /// One end of a reference in R1C1: a cell, or a row or a column alone.
    fn r1c1_part(&mut self) -> Option<Part> {
        let base = self.base?;
        let mark = self.at;
        let mut row = None;
        let mut column = None;
        if matches!(self.peek(), Some('R' | 'r')) {
            self.at += 1;
            row = Some(self.r1c1_axis(base.row, MAX_ROWS)?);
        }
        if matches!(self.peek(), Some('C' | 'c')) {
            self.at += 1;
            column = Some(self.r1c1_axis(base.col, MAX_COLS)?);
        }
        // The reference does not run into a longer word.
        if self.at == mark
            || self
                .peek()
                .is_some_and(|c| c.is_alphanumeric() || matches!(c, '_' | '.' | '('))
        {
            self.at = mark;
            return None;
        }
        Some(match (row, column) {
            (Some(row), Some(col)) => Part::Cell(Cell { col, row }),
            (Some(row), None) => Part::Row(row),
            (None, Some(col)) => Part::Column(col),
            (None, None) => return None,
        })
    }

    fn r1c1_area(&mut self) -> Option<Area> {
        let mark = self.at;
        let first = self.r1c1_part()?;
        let area = if self.peek() == Some(':') {
            self.at += 1;
            match (first, self.r1c1_part()) {
                (Part::Cell(from), Some(Part::Cell(to))) => Area::Range(from, to),
                (Part::Row(from), Some(Part::Row(to))) => Area::Rows(from, to),
                (Part::Column(from), Some(Part::Column(to))) => Area::Columns(from, to),
                _ => {
                    self.at = mark;
                    return None;
                }
            }
        } else {
            match first {
                Part::Cell(cell) => Area::Cell(cell),
                Part::Row(row) => Area::Rows(row, row),
                Part::Column(column) => Area::Columns(column, column),
            }
        };
        Some(area)
    }

    /// Counts one more parenthesis open, which also bounds how deep the parser recurses.
    fn open(&mut self) -> Result<(), Error> {
        self.nesting += 1;
        if self.nesting > MAX_NESTING {
            return Err(Error);
        }
        self.at += 1;
        Ok(())
    }

    fn group(&mut self) -> Result<Kind, Error> {
        self.open()?;
        let mut inner = self.expression(0)?;
        // A separator of arguments inside parentheses that are not a call is a union between two
        // references; beside anything else it stays a separator, which calculates as `Err:509`.
        loop {
            let mark = self.at;
            let before = self.space();
            if self.peek() == Some(self.argument_separator()) {
                self.at += 1;
                let right = self.expression(0)?;
                let operator = if starts_a_union(&inner) && joins_a_union(&right) {
                    Binary::Union
                } else {
                    Binary::List
                };
                inner = join(inner, operator, before, right);
            } else {
                self.at = mark;
                break;
            }
        }
        let close_before = self.space();
        match self.peek() {
            Some(')') => self.at += 1,
            // A parenthesis left open is an incomplete formula, not repaired: `LibreOffice` closes it.
            _ => return Err(Error),
        }
        self.nesting -= 1;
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
        self.arrays += 1;
        if self.arrays > MAX_NESTING {
            return Err(Error);
        }
        self.at += 1;
        let (columns, line) = match self.dialect {
            Dialect::Ooxml => (',', ';'),
            Dialect::OpenFormula => (';', '|'),
        };
        let mut rows = vec![Vec::new()];
        loop {
            // An item left empty (`{1,}`) is an empty item.
            let space = self.space();
            let item = match self.peek() {
                Some(character)
                    if character == columns || character == line || character == '}' =>
                {
                    Expr {
                        before: space,
                        kind: Kind::Missing,
                    }
                }
                _ => {
                    self.at -= space.chars().count();
                    self.expression(0)?
                }
            };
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
                    self.arrays -= 1;
                    return Ok(Kind::Array(rows, before));
                }
                _ => return Err(Error),
            }
        }
    }

    /// An error written where an operand goes. In XLSX, `#REF!` in capitals is the error that a
    /// deletion left in the formula, and any other spelling of it is a name that is not found: the
    /// formula text keeps the two apart, as `LibreOffice` keeps their tokens apart in memory.
    fn bare_error(&mut self) -> Result<Kind, Error> {
        let capitals = self.chars[self.at..].starts_with(&['#', 'R', 'E', 'F', '!']);
        match self.error_constant()? {
            Kind::Error(text) if text == "#REF!" && capitals && self.dialect == Dialect::Ooxml => {
                Ok(Kind::ReferenceError(None))
            }
            kind => Ok(kind),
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
        let start = self.at;
        let name = self.quoted_name()?;
        // `'a.b':Hoja1!A1` is a run of sheets whose first name is quoted.
        if self.peek() == Some(':') {
            let first_end = self.at;
            self.at += 1;
            let last = self.sheet_name().ok();
            let Some(last) = last.filter(|_| self.peek() == Some('!')) else {
                // `'nosuch':[$'S1'.A:.A]` is a name that is not found and a range from it.
                self.at = first_end;
                return Ok(Kind::Name {
                    text: self.chars[start..first_end].iter().collect(),
                    defined: false,
                });
            };
            self.at += 1;
            let target = self.at;
            if !self.is_sheet(&name) || !self.is_sheet(&last) {
                if let Some(run) = self.unknown_run(start, first_end, &name, &last) {
                    return Ok(run);
                }
                self.at = target;
            }
            return self.sheet_target(Sheets {
                first: name,
                last: Some(last),
                repeated: false,
                first_relative: false,
                last_relative: false,
            });
        }
        if self.peek() != Some('!') {
            // A text between single quotes that names no sheet is a name that is not defined, which can be a
            // label with spaces (`'Net Sales'*2`).
            return Ok(Kind::Name {
                text: self.chars[start..self.at].iter().collect(),
                defined: false,
            });
        }
        self.at += 1;
        let is_quoted_run = name.contains(':');
        let sheets = match name.split_once(':') {
            Some((first, last)) => Sheets {
                first: first.to_owned(),
                last: Some(last.to_owned()),
                repeated: false,
                first_relative: false,
                last_relative: false,
            },
            None => Sheets {
                first: name,
                last: None,
                repeated: false,
                first_relative: false,
                last_relative: false,
            },
        };
        let mut kind = self.sheet_target(sheets)?;
        // `'S1:S3'!A1:B2`, both sheets between one pair of quotes, has the `$` on both.
        if is_quoted_run
            && let Kind::Reference(Reference {
                sheets: Some(sheets),
                ..
            }) = &mut kind
        {
            sheets.last_relative = false;
        }
        Ok(kind)
    }

    /// What follows a sheet name and its `!`: a reference or the error that stands for one.
    fn sheet_target(&mut self, sheets: Sheets) -> Result<Kind, Error> {
        if self.peek() == Some('#') {
            // The `#ref!` that the office saves for a sheet that does not exist is a name.
            let written: String = self.chars[self.at..].iter().take(5).collect();
            if written == "#ref!" && sheets.last.is_none() && !self.is_sheet(&sheets.first) {
                self.at += 5;
                return Ok(Kind::Name {
                    text: format!("{}!#ref!", sheets.first),
                    defined: false,
                });
            }
            return match self.error_constant()? {
                Kind::Error(text) if text == "#REF!" => Ok(Kind::ReferenceError(Some(sheets))),
                _ => Err(Error),
            };
        }
        let start = self.at;
        let mut area = self.sheet_area()?;
        // In `S2!B1:S2!B3` the `S2` after the `:` names the sheet again and is not the cell that
        // it spells.
        if matches!(area, Area::Range(..)) && self.peek() == Some('!') {
            let end = self.at;
            self.at = start;
            match self.cell() {
                Some(first) => area = Area::Cell(first),
                None => self.at = end,
            }
        }
        // `S1!A1:'Hoja 2'!B2` is a range from a cell of one sheet to a cell of another.
        if let (Area::Cell(first), None, Some(':')) = (area, &sheets.last, self.peek()) {
            let mark = self.at;
            self.at += 1;
            if let Some((last, second)) = self.second_sheet_cell() {
                let repeated = sheetrs_core::is_same_name(&last, &sheets.first);
                return Ok(Kind::Reference(Reference {
                    sheets: Some(Sheets {
                        first: sheets.first,
                        last: (!repeated).then_some(last),
                        repeated,
                        first_relative: false,
                        last_relative: false,
                    }),
                    area: Area::Range(first, second),
                }));
            }
            self.at = mark;
        }
        let last_relative = sheets.last.is_some() && matches!(area, Area::Range(..));
        Ok(Kind::Reference(Reference {
            sheets: Some(Sheets {
                last_relative,
                ..sheets
            }),
            area,
        }))
    }

    /// The area after a sheet name: in R1C1 when the text is read from a base cell, else in A1.
    fn sheet_area(&mut self) -> Result<Area, Error> {
        if self.base.is_some() {
            let mark = self.at;
            if let Some(area) = self.r1c1_area() {
                return Ok(area);
            }
            self.at = mark;
        }
        self.area()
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
        if let Some(length) = lost_reference(&self.chars[self.at..]) {
            self.at += length;
            return Ok(Kind::ReferenceError(None));
        }
        // No other error stands in brackets.
        if self.peek() == Some('#') {
            return Err(Error);
        }
        let inside = self.at;
        let address = self.address_prefix()?;
        let is_linked = address.is_some();
        let first_sheet = match address {
            Some(name) => Some((name, true)),
            None => self.sheet_prefix()?,
        };
        let first = self.area_part()?;
        let mut last_sheet = None;
        let mut second = None;
        let mut colon = self.at;
        if self.peek() == Some(':') {
            colon = self.at;
            self.at += 1;
            last_sheet = self.sheet_prefix()?;
            second = Some(self.area_part()?);
        }
        if self.peek() != Some(']') {
            return Err(Error);
        }
        // The office reads a range that names a sheet that is not there as a name that is not
        // defined, which keeps its text without the brackets.
        let unknown = [&first_sheet, &last_sheet]
            .into_iter()
            .flatten()
            .any(|(name, _)| !self.is_sheet(name));
        if second.is_some() && unknown && !is_linked {
            let first_end: String = self.chars[inside..colon].iter().collect();
            let second_end: String = self.chars[colon + 1..self.at].iter().collect();
            let [first_end, second_end] =
                [&first_end, &second_end].map(|end| end.strip_prefix('.').unwrap_or(end));
            self.at += 1;
            return Ok(Kind::Name {
                text: format!("{first_end}:{second_end}"),
                defined: false,
            });
        }
        self.at += 1;
        let area = match (first, second) {
            (Part::Cell(cell), None) => Area::Cell(cell),
            (Part::Cell(from), Some(Part::Cell(to))) => Area::Range(from, to),
            (Part::Column(from), Some(Part::Column(to))) => Area::Columns(from, to),
            (Part::Row(from), Some(Part::Row(to))) => Area::Rows(from, to),
            _ => return Err(Error),
        };
        // A second part that repeats the sheet of the first is a range of that sheet, which keeps
        // the repetition so that ODS writes it again.
        let sheets = first_sheet.map(|(first, absolute)| {
            let repeated = last_sheet
                .as_ref()
                .is_some_and(|(last, _)| sheetrs_core::is_same_name(last, &first));
            // The second end that names the sheet again has its own `$`.
            let last_relative = last_sheet.as_ref().is_some_and(|(_, absolute)| !absolute);
            let last = last_sheet.filter(|_| !repeated);
            Sheets {
                first_relative: !absolute,
                last_relative,
                last: last.map(|(name, _)| name),
                repeated,
                first,
            }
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

    /// The `$'Sheet'.` before a cell in brackets, with whether it has the `$`, or the lone `.` of
    /// the sheet of the formula.
    fn sheet_prefix(&mut self) -> Result<Option<(String, bool)>, Error> {
        if self.peek() == Some('.') {
            self.at += 1;
            return Ok(None);
        }
        let absolute = self.peek() == Some('$');
        if absolute {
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
        Ok(Some((name, absolute)))
    }

    /// `'file:///a.ods'#$Sheet.`, the sheet of a reference to another document, when the text
    /// holds one here.
    fn address_prefix(&mut self) -> Result<Option<String>, Error> {
        let mark = self.at;
        if self.peek() != Some('\'') {
            return Ok(None);
        }
        let address = self.quoted_name()?;
        if self.peek() != Some('#') {
            self.at = mark;
            return Ok(None);
        }
        self.at += 1;
        let (sheet, _) = self.sheet_prefix()?.ok_or(Error)?;
        Ok(Some(sheetrs_core::linked_sheet_name(&address, &sheet)))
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
        while self.peek().is_some_and(continues_name) {
            self.at += 1;
        }
        let word: String = self.chars[start..self.at].iter().collect();
        // A function may be followed by spaces before its parenthesis.
        let after_word = self.at;
        let gap = self.space();
        if self.peek() == Some('(') && !gap.is_empty() {
            return self.call(word, true);
        }
        self.at = after_word;
        match self.peek() {
            Some('(') => return self.call(word, false),
            Some('!') => {
                self.at += 1;
                let sheets = Sheets {
                    first: word,
                    last: None,
                    repeated: false,
                    first_relative: false,
                    last_relative: false,
                };
                return self.sheet_target(sheets);
            }
            Some(':') => {
                // `S1:'Hoja 2'!A1` is a run of sheets.
                let mark = self.at;
                self.at += 1;
                let quoted = self.peek() == Some('\'');
                let last = if quoted {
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
                    let target = self.at;
                    if !self.is_sheet(&word) || !self.is_sheet(&last) {
                        let first_end = start + word.chars().count();
                        if let Some(name) = self.unknown_run(start, first_end, &word, &last) {
                            return Ok(name);
                        }
                        self.at = target;
                    }
                    let sheets = Sheets {
                        first: word,
                        last: Some(last),
                        repeated: false,
                        first_relative: false,
                        last_relative: false,
                    };
                    return self.sheet_target(sheets);
                }
                self.at = mark;
            }
            _ => {}
        }
        let length = word.chars().count();
        let word = match word.strip_prefix("_xlpm.") {
            Some(rest) => rest.to_owned(),
            None => word,
        };
        // The truth values win over a name spelled as them, as the oracle reads them.
        if word.eq_ignore_ascii_case("true") || word.eq_ignore_ascii_case("false") {
            return Ok(Kind::Boolean(word.eq_ignore_ascii_case("true")));
        }
        let defined = self
            .context
            .names
            .iter()
            .any(|name| sheetrs_core::is_same_name(name, &word));
        if !defined {
            if word == "INF" {
                return Ok(Kind::Number(f64::INFINITY));
            }
            self.at = start;
            if let Ok(area) = self.area() {
                return Ok(Kind::Reference(Reference { sheets: None, area }));
            }
            self.at = start + length;
        }
        if self.dialect == Dialect::Ooxml && self.peek() == Some('[') {
            let specifier = self.specifier()?;
            return Ok(Kind::TableReference {
                table: word,
                specifier,
            });
        }
        Ok(Kind::Name {
            text: word,
            defined,
        })
    }

    /// The brackets after the name of a table, up to the one that closes the first. A `'` takes the
    /// next character as it is.
    fn specifier(&mut self) -> Result<String, Error> {
        let start = self.at;
        let mut depth = 0_usize;
        while let Some(character) = self.peek() {
            self.at += 1;
            match character {
                '\'' => self.at += 1,
                '[' => depth += 1,
                ']' => {
                    depth -= 1;
                    if depth == 0 {
                        return Ok(self.chars[start..self.at].iter().collect());
                    }
                }
                _ => {}
            }
        }
        Err(Error)
    }

    /// Whether `name` is a sheet of the workbook, or may be one when the sheets are not known.
    fn is_sheet(&self, name: &str) -> bool {
        self.context.sheets.is_none_or(|sheets| {
            sheets
                .iter()
                .any(|sheet| sheetrs_core::is_same_name(sheet, name))
        })
    }

    /// The range from the first end of a run of sheets, a cell or a name that is not found, to what
    /// follows the `!` when that is no cell (see [`Parser::unknown_run`]).
    fn range_from_unknown_end(
        &mut self,
        start: usize,
        first_end: usize,
        first: &str,
        last: &str,
    ) -> Option<Kind> {
        let right = if !self.is_sheet(last) {
            // The last end is no sheet: what follows the colon is one name.
            while self.peek().is_some_and(|c| {
                !c.is_whitespace()
                    && !matches!(
                        c,
                        ',' | ';' | ')' | '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<' | '>' | '%'
                    )
            }) {
                self.at += 1;
            }
            Kind::Name {
                text: self.chars[first_end + 1..self.at].iter().collect(),
                defined: false,
            }
        } else if self.peek() == Some('#') {
            match self.error_constant().ok()? {
                Kind::Error(text) if text == "#REF!" => Kind::ReferenceError(None),
                _ => return None,
            }
        } else {
            let area = self.sheet_area().ok()?;
            Kind::Reference(Reference {
                sheets: Some(Sheets {
                    first: last.to_owned(),
                    last: None,
                    repeated: false,
                    first_relative: false,
                    last_relative: false,
                }),
                area,
            })
        };
        let left = if self.is_sheet(first) {
            // A first end that is a sheet and a cell too (`S1`) is the cell.
            let end = self.at;
            self.at = start;
            let cell = self.cell().filter(|_| self.at == first_end);
            self.at = end;
            cell.map(|cell| {
                Kind::Reference(Reference {
                    sheets: None,
                    area: Area::Cell(cell),
                })
            })
        } else {
            None
        }
        .unwrap_or_else(|| Kind::Name {
            text: self.chars[start..first_end].iter().collect(),
            defined: false,
        });
        Some(range_of(left, right))
    }

    /// A run of sheets from `start` to its `!` with an end that is not a sheet, quoted or not,
    /// and the cell after it: one name that is not found, as `LibreOffice` keeps it. A `:` and a
    /// cell after it make a range from the name to that cell (`nosuch:S1!A1:B2`,
    /// `nosuch:S1!A1:[.B2]` in ODS). When a column, a row or `#REF!` follows instead, the first
    /// end is a name that is not found and the rest is the reference of the last sheet
    /// (`nosuch:S1!A:A` is the range from `nosuch` to `S1!A:A`). `None` for the other cases, which
    /// the oracle is not observed on (a first end that is a sheet before a column).
    fn unknown_run(
        &mut self,
        start: usize,
        first_end: usize,
        first: &str,
        last: &str,
    ) -> Option<Kind> {
        let target = self.at;
        if self.cell().is_none() {
            self.at = target;
            return self.range_from_unknown_end(start, first_end, first, last);
        }
        let name = Kind::Name {
            text: self.chars[start..self.at].iter().collect(),
            defined: false,
        };
        let mark = self.at;
        if self.peek() == Some(':') {
            self.at += 1;
            let end = match self.peek() {
                Some('[') if self.dialect == Dialect::OpenFormula => self.bracket_reference().ok(),
                _ => self.cell().map(|cell| {
                    Kind::Reference(Reference {
                        sheets: None,
                        area: Area::Cell(cell),
                    })
                }),
            };
            if let Some(end) = end {
                return Some(range_of(name, end));
            }
            self.at = mark;
        }
        Some(name)
    }

    fn argument_separator(&self) -> char {
        match self.dialect {
            // The oracle writes the arguments of a formula in R1C1 with `;`.
            Dialect::Ooxml if self.base.is_some() => ';',
            Dialect::Ooxml => ',',
            Dialect::OpenFormula => ';',
        }
    }

    fn call(&mut self, name: String, spaced: bool) -> Result<Kind, Error> {
        self.open()?;
        let function = if name
            .as_bytes()
            .get(.."_xludf.".len())
            .is_some_and(|prefix| prefix.eq_ignore_ascii_case(b"_xludf."))
        {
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
                    // A call with no arguments has one empty argument that is not written; its
                    // spaces are the ones before the closing parenthesis.
                    let close_before =
                        if arguments.is_empty() && matches!(value.kind, Kind::Missing) {
                            value.before + &separator_before
                        } else {
                            arguments.push(Argument {
                                value,
                                separator_before: String::new(),
                            });
                            separator_before
                        };
                    self.nesting -= 1;
                    return Ok(Kind::Call {
                        function,
                        spaced,
                        arguments,
                        close_before,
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

/// Whether `expression` can be an end of a range: a reference, or a function or parentheses that
/// give one, or a name that is defined. Before the `:` any name and `IF` also can.
fn ends_a_range(expression: &Expr, before_the_colon: bool) -> bool {
    match &expression.kind {
        // A sheet after the `:` is the far end of a run of sheets, not a range.
        Kind::Reference(reference) => before_the_colon || reference.sheets.is_none(),
        // What a deletion of lines or sheets leaves as an end, which is an error to calculate.
        Kind::ReferenceError(_) => true,
        // After the `:` only a name that is defined is an end.
        Kind::Name { defined, .. } => before_the_colon || *defined,
        Kind::Call {
            function: Function::Known(name),
            ..
        } => match name.as_str() {
            "OFFSET" | "INDIRECT" | "INDEX" | "CHOOSE" | "XLOOKUP" | "IFS" | "SWITCH"
            | "IFERROR" | "IFNA" => true,
            "IF" => before_the_colon,
            _ => false,
        },
        Kind::Group(inner, _) => ends_a_range(inner, true) || starts_a_union(inner),
        Kind::Chain { links, .. } => links.iter().all(|link| {
            matches!(
                link.operator,
                Binary::Range | Binary::Intersection | Binary::Union
            )
        }),
        _ => false,
    }
}

/// Whether the operands of a `:` that the reading of a reference left are a range the oracle reads:
/// two ends of a range, an error on either side, a name that is not found before a reference, or
/// the name that a run of sheets with an end that is not a sheet makes after it.
fn can_range(left: &Expr, right: &Expr) -> bool {
    let is_error = |operand: &Expr| matches!(operand.kind, Kind::Error(_));
    let is_reference =
        |operand: &Expr| matches!(operand.kind, Kind::Reference(_) | Kind::ReferenceError(_));
    (ends_a_range(left, true) && ends_a_range(right, false))
        || is_error(left)
        || is_error(right)
        || (matches!(left.kind, Kind::Name { defined: false, .. }) && is_reference(right))
        || matches!(&right.kind, Kind::Name { text, .. } if text.contains('!'))
}

/// Whether the operand can be one side of an intersection: a reference, or something that can
/// stand for one.
fn can_intersect(operand: &Expr) -> bool {
    !matches!(
        operand.kind,
        Kind::Text(_) | Kind::Boolean(_) | Kind::Array(..) | Kind::Missing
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

/// The length, with its `]`, of the rest of a reference in brackets that has `#REF!` in place of
/// a sheet, a column, a row or a cell (`#REF!]`, `.A#REF!]`, `$Sheet.#REF!#REF!:.B2]`), which
/// the office loads as a lost reference; `None` for any other text.
pub(crate) fn lost_reference(rest: &[char]) -> Option<usize> {
    let mut at = 0;
    let mut quoted = false;
    let mut lost = false;
    while let Some(&character) = rest.get(at) {
        match character {
            '\'' => quoted = !quoted,
            _ if quoted => {}
            ']' => return lost.then_some(at + 1),
            '#' if rest[at..].starts_with(&['#', 'R', 'E', 'F', '!']) => {
                lost = true;
                at += 4;
            }
            '$' | '.' | ':' | '_' => {}
            _ if character.is_alphanumeric() => {}
            _ => return None,
        }
        at += 1;
    }
    None
}

/// The range from what `left` is to what `right` is, with no space written.
fn range_of(left: Kind, right: Kind) -> Kind {
    let operand = |kind| Expr {
        before: String::new(),
        kind,
    };
    Kind::Chain {
        first: Box::new(operand(left)),
        links: vec![Link {
            operator: Binary::Range,
            operator_before: String::new(),
            operand: operand(right),
        }],
    }
}

/// Joins two operands; the space before the left one becomes that of the whole. A left operand
/// that is a chain of operators of the same precedence gets one step more.
fn join(mut left: Expr, operator: Binary, operator_before: String, right: Expr) -> Expr {
    let link = Link {
        operator,
        operator_before,
        operand: right,
    };
    if let Kind::Chain { links, .. } = &mut left.kind
        && links
            .last()
            .is_some_and(|last| precedence(last.operator) == precedence(operator))
    {
        links.push(link);
        return left;
    }
    let before = std::mem::take(&mut left.before);
    Expr {
        before,
        kind: Kind::Chain {
            first: Box::new(left),
            links: vec![link],
        },
    }
}

/// The operand with one percent sign more after it.
fn percent(mut operand: Expr, space: String) -> Expr {
    if let Kind::Percent(_, signs) = &mut operand.kind {
        signs.push(space);
        return operand;
    }
    let before = std::mem::take(&mut operand.before);
    Expr {
        before,
        kind: Kind::Percent(Box::new(operand), vec![space]),
    }
}

/// One end of a range without brackets that starts at `at`: a cell, a column or a row, with the
/// sheet before a `.` when it has one. Returns where it ends and the sheet.
fn kept_end(chars: &[char], at: usize) -> Option<(usize, Option<String>)> {
    let is = |at: usize, wanted: fn(&char) -> bool| chars.get(at).is_some_and(wanted);
    let past = |mut at: usize, wanted: fn(&char) -> bool| {
        while is(at, wanted) {
            at += 1;
        }
        at
    };
    let dollar = |at: usize| at + usize::from(is(at, |c| *c == '$'));
    let name = dollar(at);
    let quoted = is(name, |c| *c == '\'');
    let (close, sheet) = if quoted {
        let mut close = name + 1;
        // Two quotes are one of the name.
        loop {
            match chars.get(close)? {
                '\'' if chars.get(close + 1) == Some(&'\'') => close += 2,
                '\'' => break,
                _ => close += 1,
            }
        }
        let sheet: String = chars[name + 1..close].iter().collect();
        (close + 1, sheet.replace("''", "'"))
    } else {
        let close = past(name, |c| c.is_alphanumeric() || *c == '_');
        (close, chars[name..close].iter().collect::<String>())
    };
    // A number with decimals is no sheet and cell.
    let number = !quoted && sheet.chars().all(|c| c.is_ascii_digit());
    let sheet = (is(close, |c| *c == '.') && !number).then_some(sheet);
    let start = if sheet.is_some() { close + 1 } else { at };
    let column = dollar(start);
    let letters = past(column, char::is_ascii_alphabetic);
    let row = dollar(letters);
    let end = past(row, char::is_ascii_digit);
    let has_column = (1..=3).contains(&(letters - column));
    let end = match (has_column, end > row) {
        (_, true) if letters - column <= 3 => end,
        (true, false) => letters,
        _ => return None,
    };
    Some((end, sheet))
}
