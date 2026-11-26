//! Which formula texts of ODS `LibreOffice` keeps the cached result of when it loads them.

use std::cell::RefCell;
use std::collections::HashMap;
use std::sync::OnceLock;

/// One line per function: its name in ODS and the fewest and the most arguments that a call of it
/// compiles with, separated by tabs. `crates/sheetrs-testkit/oracle/arity.py` writes it.
const ARITIES: &str = include_str!("../data/arity.tsv");

/// The arities by the name of the function in upper case.
fn arities() -> &'static HashMap<String, (usize, usize)> {
    static TABLE: OnceLock<HashMap<String, (usize, usize)>> = OnceLock::new();
    TABLE.get_or_init(|| {
        ARITIES
            .lines()
            .filter_map(|line| {
                let mut fields = line.split('\t');
                let name = fields.next()?.to_ascii_uppercase();
                let fewest = fields.next()?.parse().ok()?;
                let most = fields.next()?.parse().ok()?;
                Some((name, (fewest, most)))
            })
            .collect()
    })
}

/// What is open at a point of the text.
enum Frame {
    /// A parenthesis that is not a call.
    Group { separators: usize, content: bool },
    /// The arguments of a call, with the fewest and the most that a call of its function takes
    /// when the function is known.
    Call {
        arity: Option<(usize, usize)>,
        separators: usize,
        content: bool,
    },
    /// An inline array; `plain` while it holds only numbers and texts. `;` ends a cell and `|` a
    /// row: `columns` is the number of cells of the row being read and `width` that of the rows
    /// that are done, which the rows of the array all have.
    Array {
        plain: bool,
        content: bool,
        columns: usize,
        width: Option<usize>,
    },
}

impl Frame {
    fn is_array(&self) -> bool {
        matches!(self, Self::Array { .. })
    }

    /// Whether the call has a number of arguments that `LibreOffice` compiles it with.
    fn arity_fits(&self) -> bool {
        let Self::Call {
            arity,
            separators,
            content,
        } = self
        else {
            return true;
        };
        let count = if *separators == 0 && !*content {
            0
        } else {
            separators + 1
        };
        arity.is_none_or(|(fewest, most)| (fewest..=most).contains(&count))
    }
}

fn is_name_start(c: char) -> bool {
    c.is_ascii_alphabetic() || matches!(c, '_' | '$' | '?') || !c.is_ascii()
}

fn is_name_part(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.' | '$') || !c.is_ascii()
}

fn is_digit_or_comma(c: char) -> bool {
    c.is_ascii_digit() || c == ','
}

/// The texts of the errors that a cell can hold. A formula that is one of them alone is the
/// value, not a formula that compiles, and none of them can be the name of a function.
const ERRORS: [&str; 8] = [
    "#N/A", "#NAME?", "#REF!", "#VALUE!", "#DIV/0!", "#NUM!", "#NULL!", "#SPILL!",
];

/// Whether `text` is `word`, in any case, as far as ASCII letters go.
fn text_is(text: &[char], word: &str) -> bool {
    text.len() == word.chars().count()
        && text
            .iter()
            .zip(word.chars())
            .all(|(found, wanted)| found.eq_ignore_ascii_case(&wanted))
}

/// The text of the error of a reference that is lost.
const LOST_REFERENCE: &str = "#REF!";

/// The most arguments that a call takes.
const MOST_ARGUMENTS: usize = 255;

/// The number of the last column of a sheet, `XFD`, and of its last row.
const LAST_COLUMN: usize = 16_384;
const LAST_ROW: usize = 1_048_576;

/// Whether `name` is the address of a cell: letters of a column up to the last one and the digits
/// of a row, each with an optional `$` before it. Such a name is not that of a function.
fn is_cell_address(name: &[char]) -> bool {
    let rest = name.strip_prefix(&['$']).unwrap_or(name);
    let letters = rest.iter().take_while(|c| c.is_ascii_alphabetic()).count();
    let rest = &rest[letters..];
    let rest = rest.strip_prefix(&['$']).unwrap_or(rest);
    if !(1..=3).contains(&letters) || rest.is_empty() || !rest.iter().all(char::is_ascii_digit) {
        return false;
    }
    let column = name
        .iter()
        .filter(|c| c.is_ascii_alphabetic())
        .take(letters)
        .fold(0, |number, c| {
            number * 26 + usize::from(c.to_ascii_uppercase() as u8 - b'A' + 1)
        });
    let row = rest.iter().fold(0_usize, |number, digit| {
        number
            .saturating_mul(10)
            .saturating_add(usize::from(*digit as u8 - b'0'))
    });
    (1..=LAST_COLUMN).contains(&column) && (1..=LAST_ROW).contains(&row)
}

struct Scanner {
    /// The grammar of the text. In those of `LibreOffice` and Excel a `]` that closes no bracket is
    /// an error and not an operand.
    grammar: Grammar,
    chars: Vec<char>,
    /// Where the last `]` is, if there is one.
    last_close: Option<usize>,
    /// Holds the upper case name of a function while its arity is looked up.
    name: String,
    at: usize,
    stack: Vec<Frame>,
    /// Whether an operand is expected next.
    operand: bool,
    /// Whether nothing has come since the last opening or separator.
    fresh: bool,
    /// Whether the last thing read is a `+` that opens the arguments of a call.
    lone_plus: bool,
    /// Where the last number with a decimal point and a digit ends.
    decimal_end: usize,
    /// Where the last number ends.
    number_end: usize,
    /// Where the last number with a comma in it ends.
    comma_end: usize,
}

/// The grammars of formulas that an ODS document can name by the namespace of a prefix.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Grammar {
    /// `OpenFormula`, the namespace `urn:oasis:names:tc:opendocument:xmlns:of:1.2`. A formula
    /// without a prefix of a grammar is read in it as well.
    OpenFormula,
    /// The grammar of `LibreOffice`, the namespace `http://openoffice.org/2004/calc`.
    Calc,
    /// The grammar of Excel, the namespace `http://schemas.microsoft.com/office/excel/formula`.
    Excel,
}

/// The text of a formula after its grammar prefix, and the grammar it is read in. A text that
/// does not start with a prefix that `declared` names is read whole.
fn formula_body<'t>(text: &'t str, declared: &[(&str, Grammar)]) -> (&'t str, Grammar) {
    grammar_prefix(text)
        .and_then(|prefix| {
            declared
                .iter()
                .find(|(name, _)| *name == prefix)
                .map(|(_, grammar)| (&text[prefix.len() + 1..], *grammar))
        })
        .unwrap_or((text, Grammar::OpenFormula))
}

/// The text before the first colon of `text` when it has the shape of the prefix of a namespace:
/// a letter or `_` and then letters, digits, `_`, `.` and `-`.
#[must_use]
pub fn grammar_prefix(text: &str) -> Option<&str> {
    let (prefix, _) = text.split_once(':')?;
    let mut characters = prefix.chars();
    let first = characters.next()?;
    let shaped = (first.is_ascii_alphabetic() || first == '_')
        && characters.all(|c| c.is_alphanumeric() || matches!(c, '_' | '.' | '-'));
    shaped.then_some(prefix)
}

/// Whether `LibreOffice` keeps the result that a cell caches with the formula `text`, as far as
/// the text goes: the cell is calculated again, or an error replaces its result, when `text`
/// does not compile. A call of a function that it calculates on load is not looked at here, nor
/// is a text that is only the prefix of a grammar, which leaves the cell empty.
///
/// `declared` are the namespace prefixes in scope that name a formula grammar, with the grammar;
/// a text that starts with one of them and a colon is read in that grammar, and any other text
/// is read as it is, colons included.
#[must_use]
pub fn keeps_cached_result(text: &str, declared: &[(&str, Grammar)]) -> bool {
    let (body, grammar) = formula_body(text, declared);
    if ERRORS.contains(&body) {
        return false;
    }
    let body = body.trim_start_matches(' ');
    let body = match body.strip_prefix('=') {
        Some(rest) if rest.trim_start_matches(' ').starts_with('=') => return false,
        Some(rest) => rest,
        None => body,
    };
    Scanner::new(body, grammar).compiles()
}

/// The buffers of a [`Scanner`].
#[derive(Default)]
struct Buffers {
    chars: Vec<char>,
    name: String,
    stack: Vec<Frame>,
}

thread_local! {
    /// The buffers that the last scanner of the thread left.
    static SPARE: RefCell<Buffers> = RefCell::new(Buffers::default());
}

impl Scanner {
    fn new(body: &str, grammar: Grammar) -> Self {
        let Buffers {
            mut chars,
            mut name,
            mut stack,
        } = SPARE.with_borrow_mut(std::mem::take);
        chars.clear();
        chars.extend(body.chars());
        name.clear();
        stack.clear();
        Scanner {
            grammar,
            last_close: chars.iter().rposition(|c| *c == ']'),
            chars,
            name,
            at: 0,
            stack,
            operand: true,
            fresh: true,
            lone_plus: false,
            decimal_end: 0,
            number_end: 0,
            comma_end: 0,
        }
    }

    fn peek(&self, offset: usize) -> Option<char> {
        self.chars.get(self.at + offset).copied()
    }

    fn count_while(&self, from: usize, test: impl Fn(char) -> bool) -> usize {
        self.chars
            .get(from..)
            .map_or(0, |rest| rest.iter().take_while(|c| test(**c)).count())
    }

    /// The place of the `(` that follows the name that ends at `end`, if a call is there.
    fn call_paren(&self, end: usize) -> Option<usize> {
        let spaces = self.count_while(end, |c| c == ' ');
        (self.chars.get(end + spaces) == Some(&'(')).then_some(end + spaces)
    }

    /// Whether a `[` at the current place has no `]` and nothing after it.
    fn is_empty_reference(&self) -> bool {
        let rest = &self.chars[self.at + 1..];
        let rest = rest.strip_prefix(&['.']).unwrap_or(rest);
        self.last_close.is_none_or(|close| close < self.at)
            && rest.iter().all(|c| c.is_whitespace())
    }

    /// How many characters the `[` at the current place and the brackets it opens take when
    /// nothing is in them but the point of an address on the sheet of the formula: 2 for `[]`
    /// and 3 for `[.]`; 0 for any other.
    fn empty_pair(&self) -> usize {
        match (self.peek(1), self.peek(2)) {
            (Some(']'), _) => 2,
            (Some('.'), Some(']')) => 3,
            _ => 0,
        }
    }

    /// Whether the `[` at the current place opens an empty pair of brackets and nothing but
    /// spaces follows it.
    fn is_empty_pair_at_end(&self) -> bool {
        let width = self.empty_pair();
        width > 0 && self.chars[self.at + width..].iter().all(|c| *c == ' ')
    }

    fn mark_content(&mut self) {
        match self.stack.last_mut() {
            Some(
                Frame::Group { content, .. }
                | Frame::Call { content, .. }
                | Frame::Array { content, .. },
            ) => *content = true,
            None => {}
        }
    }

    fn mark_impure(&mut self) {
        if let Some(Frame::Array { plain, .. }) = self.stack.last_mut() {
            *plain = false;
        }
    }

    /// Counts the separator `c` in the open frame; `false` when none is open or it ends a row of
    /// an array that is not as wide as the ones before.
    fn separate(&mut self, c: char) -> bool {
        match self.stack.last_mut() {
            Some(Frame::Group { separators, .. } | Frame::Call { separators, .. }) => {
                *separators += 1;
            }
            Some(Frame::Array { columns, width, .. }) => {
                if c == ';' {
                    *columns += 1;
                } else {
                    if width.is_some_and(|rows| rows != *columns) {
                        return false;
                    }
                    *width = Some(*columns);
                    *columns = 1;
                }
            }
            None => return false,
        }
        self.operand = true;
        self.fresh = true;
        true
    }

    fn open(&mut self, frame: Frame, after: usize) {
        self.mark_content();
        self.mark_impure();
        self.stack.push(frame);
        self.at = after;
        self.operand = true;
        self.fresh = true;
    }

    /// Takes the operand that ends at `end` and leaves the scanner expecting an operator.
    fn operand_to(&mut self, end: usize) {
        self.mark_content();
        self.at = end;
        self.operand = false;
        self.fresh = false;
    }

    /// Takes the rest of the text as part of an operand: what follows is not looked at.
    fn operand_to_end(&mut self) {
        self.mark_impure();
        self.operand_to(self.chars.len());
    }

    fn operator(&mut self, width: usize) {
        self.mark_impure();
        self.at += width;
        self.operand = true;
        self.fresh = false;
    }

    /// The fewest and the most arguments of the function that the text `from..to` names.
    fn arity_of(&mut self, from: usize, to: usize) -> Option<(usize, usize)> {
        self.name.clear();
        self.name
            .extend(self.chars[from..to].iter().map(char::to_ascii_uppercase));
        arities().get(self.name.as_str()).copied()
    }

    /// Takes the operand `from..end`, or the call that it names when `(` follows it and `names`
    /// says that the text can be the name of a function.
    fn operand_or_call(&mut self, from: usize, end: usize, names: bool) {
        match self.call_paren(end).filter(|_| names) {
            Some(paren) => {
                let arity = self.arity_of(from, end);
                self.open(
                    Frame::Call {
                        arity,
                        separators: 0,
                        content: false,
                    },
                    paren + 1,
                );
            }
            None => self.operand_to(end),
        }
    }

    /// How many `!` start at the current place.
    fn bangs(&self) -> usize {
        self.count_while(self.at, |c| c == '!')
    }

    /// Whether the text compiles; the buffers go back to the thread.
    fn compiles(mut self) -> bool {
        let verdict = self.scan();
        SPARE.with_borrow_mut(|spare| {
            *spare = Buffers {
                chars: self.chars,
                name: self.name,
                stack: self.stack,
            };
        });
        verdict
    }

    fn scan(&mut self) -> bool {
        while let Some(c) = self.peek(0) {
            if c == ' ' {
                self.at += 1;
                continue;
            }
            // Two `!` that no other follows are as a space.
            if c == '!' && matches!(self.bangs(), 2 | 3) {
                self.at += 2;
                continue;
            }
            // So are two `$` that no name goes on from.
            if c == '$'
                && self.peek(1) == Some('$')
                && self
                    .peek(2)
                    .is_none_or(|next| !is_name_part(next) && !matches!(next, '\\' | ']' | '{'))
            {
                self.at += 2;
                continue;
            }
            if c == '!' && self.bangs() >= 4 {
                if self.operand {
                    self.operand_to_end();
                    continue;
                }
                return false;
            }
            let after_plus = self.lone_plus;
            self.lone_plus = false;
            let accepted = if self.operand {
                self.read_operand(c, after_plus)
            } else {
                self.read_operator(c)
            };
            if !accepted {
                return false;
            }
        }
        // An operand that is still due is missing, unless nothing has been read.
        if self.operand && !(self.fresh && self.stack.is_empty()) {
            if !self.fresh && !self.lone_plus {
                return false;
            }
            match self.stack.last() {
                None | Some(Frame::Group { .. } | Frame::Array { .. }) => return false,
                Some(Frame::Call { separators, .. }) if *separators > 0 => return false,
                _ => {}
            }
        }
        while let Some(frame) = self.stack.pop() {
            let fits = match &frame {
                Frame::Array {
                    plain,
                    content,
                    columns,
                    width,
                } => *plain && *content && width.is_none_or(|rows| rows == *columns),
                other => other.arity_fits(),
            };
            if !fits {
                return false;
            }
        }
        true
    }

    /// Closes the array that is open, which must hold only numbers and texts.
    fn close_array(&mut self) -> bool {
        let Some(Frame::Array {
            plain: true,
            columns,
            width,
            ..
        }) = self.stack.last()
        else {
            return false;
        };
        if width.is_some_and(|rows| rows != *columns) || (self.operand && !self.fresh) {
            return false;
        }
        self.stack.pop();
        self.mark_content();
        self.operand = false;
        self.fresh = false;
        self.at += 1;
        true
    }

    /// Reads at `c` where an operand is expected; `false` when `LibreOffice` rejects the text.
    fn read_operand(&mut self, c: char, after_plus: bool) -> bool {
        match c {
            '+' | '-' => {
                self.lone_plus = c == '+'
                    && (self.fresh || after_plus)
                    && matches!(self.stack.last(), Some(Frame::Call { .. }));
                self.at += 1;
                self.fresh = false;
            }
            '(' => self.open(
                Frame::Group {
                    separators: 0,
                    content: false,
                },
                self.at + 1,
            ),
            '{' => self.open(
                Frame::Array {
                    plain: true,
                    content: false,
                    columns: 1,
                    width: None,
                },
                self.at + 1,
            ),
            ')' => {
                let closes = (self.fresh || after_plus)
                    && match self.stack.last() {
                        None | Some(Frame::Array { .. } | Frame::Group { separators: 0, .. }) => {
                            false
                        }
                        Some(frame) => frame.arity_fits(),
                    };
                if !closes {
                    return false;
                }
                self.stack.pop();
                self.operand_after_close();
            }
            '}' => return self.close_array(),
            ';' => return self.fresh && self.separate_at(';'),
            '|' => {
                return self.fresh
                    && self.stack.last().is_some_and(Frame::is_array)
                    && self.separate_at('|');
            }
            '>' if self.peek(1) == Some('>') => {
                // `>>` stands for an operand.
                self.mark_impure();
                self.operand_or_call(self.at, self.at + 2, true);
            }
            '@' => {
                // The operator of the implicit intersection, which needs an operand.
                if let Some(paren) = self.call_paren(self.at + 1) {
                    let frame = Frame::Call {
                        arity: Some((1, MOST_ARGUMENTS)),
                        separators: 0,
                        content: false,
                    };
                    self.open(frame, paren + 1);
                } else {
                    self.at += 1;
                    self.fresh = false;
                }
            }
            '"' | '\'' => return self.read_quoted(c),
            '[' => self.read_bracket(),
            '#' => self.read_error_text(),
            ']' if self.grammar != Grammar::OpenFormula => return false,
            ']' | '`' | '\\' => {
                self.mark_impure();
                self.operand_or_call(self.at, self.at + 1, true);
            }
            _ => return self.read_number_or_name(c),
        }
        true
    }

    /// Reads the `[` at the current place where an operand is expected.
    fn read_bracket(&mut self) {
        self.mark_impure();
        if self.is_empty_reference() {
            self.at = self.chars.len();
        } else if self.empty_pair() > 0 {
            // An empty pair of brackets is no operand at the end of the text, and takes the rest
            // of the text with it where something follows.
            if self.is_empty_pair_at_end() {
                self.at = self.chars.len();
            } else {
                self.operand_to(self.chars.len());
            }
        } else {
            let close = self.chars[self.at..].iter().position(|c| *c == ']');
            self.operand_to(close.map_or(self.chars.len(), |offset| self.at + offset + 1));
        }
    }

    /// Reads the `#` at the current place where an operand is expected: the text of an error, or,
    /// when no letter, digit or one of `/`, `!` and `?` follows, an operand that takes the rest of
    /// the text with it.
    fn read_error_text(&mut self) {
        self.mark_impure();
        // The error of a reference that is lost goes on with a name, which is a call when it ends in
        // a letter.
        if self.has_lost_reference(self.at) {
            let mut end = self.at + LOST_REFERENCE.len();
            loop {
                end += self.count_while(end, is_name_part);
                if !self.has_lost_reference(end) {
                    break;
                }
                end += LOST_REFERENCE.len();
            }
            let names = self.chars[end - 1].is_ascii_alphabetic();
            self.operand_or_call(self.at, end, names);
            return;
        }
        // The text of an error is letters and digits, with `/` in them, and may end in one `!` or
        // `?`; the `!` or `?` ends it.
        let ending = |from: usize| usize::from(matches!(self.chars.get(from), Some('!' | '?')));
        let end = match self.peek(1) {
            Some(next) if next.is_ascii_alphanumeric() => {
                let body = self.count_while(self.at + 1, |c| c.is_ascii_alphanumeric() || c == '/');
                self.at + 1 + body + ending(self.at + 1 + body)
            }
            Some('/') => {
                let body = self.count_while(self.at + 2, |c| c.is_ascii_alphanumeric());
                self.at + 2 + body + ending(self.at + 2 + body)
            }
            Some('!' | '?') => self.at + 2,
            Some(_) => {
                self.operand_to_end();
                return;
            }
            None => self.at + 1,
        };
        // The text of an error is not a name that a call can have.
        let text = &self.chars[self.at..end];
        let names = !ERRORS.iter().any(|error| text_is(text, error));
        self.operand_or_call(self.at, end, names);
    }

    fn operand_after_close(&mut self) {
        self.operand = false;
        self.fresh = false;
        self.at += 1;
    }

    fn separate_at(&mut self, c: char) -> bool {
        self.at += 1;
        self.separate(c)
    }

    /// Reads the text or the name of a sheet in `quote`s; `false` when `LibreOffice` rejects it.
    fn read_quoted(&mut self, quote: char) -> bool {
        let mut end = self.at + 1;
        let mut closed = false;
        let mut doubled = false;
        while let Some(&c) = self.chars.get(end) {
            end += 1;
            if c == quote {
                if self.chars.get(end) == Some(&quote) {
                    end += 1;
                    doubled = true;
                } else {
                    closed = true;
                    break;
                }
            }
        }
        if !closed {
            self.mark_impure();
        }
        if quote != '\'' {
            self.operand_to(end);
            return true;
        }
        // A name that is not closed and has a quote in it, written twice, is not one.
        if !closed && doubled {
            return false;
        }
        // The name of a sheet goes on with the address that follows it, after a `.` or a `#`.
        if closed && matches!(self.chars.get(end), Some('.' | '#')) {
            let address = self.count_while(end + 1, is_name_part);
            match self.chars.get(end + 1) {
                _ if address > 0 => end += 1 + address,
                Some('(') => end += 2,
                Some(')') => {
                    self.operand_to_end();
                    return true;
                }
                _ => return false,
            }
        }
        self.mark_impure();
        self.operand_or_call(self.at, end, true);
        true
    }

    /// The end of the number that starts at the current place, if one does.
    fn number_end(&self) -> Option<usize> {
        let first = self.peek(0)?;
        if first.is_ascii_digit() || first == ',' {
            let mut end = self.at + self.count_while(self.at, is_digit_or_comma);
            if self.chars.get(end) == Some(&'.') {
                end += 1 + self.count_while(end + 1, is_digit_or_comma);
            }
            Some(end)
        } else {
            None
        }
    }

    /// The end of the exponent that follows a number that ends at `from`, and whether it has
    /// digits; `None` when what follows the `e` makes the formula wrong.
    fn exponent_end(&self, from: usize) -> Option<(usize, bool)> {
        if !matches!(self.chars.get(from), Some('e' | 'E')) {
            return Some((from, false));
        }
        // The digits of an exponent have one decimal point at most.
        let digits = |start: usize| {
            let whole = self.count_while(start, is_digit_or_comma);
            if self.chars.get(start + whole) == Some(&'.') {
                whole + 1 + self.count_while(start + whole + 1, is_digit_or_comma)
            } else {
                whole
            }
        };
        let signs = |start: usize| self.count_while(start, |c| matches!(c, '+' | '-'));
        let after = from + 1;
        let next = self.chars.get(after).copied();
        let signed = signs(after) > 0
            && self
                .chars
                .get(after + signs(after))
                .is_some_and(char::is_ascii_digit);
        if signed {
            // The letters after a signed exponent do not go on with it, but another exponent
            // does.
            let mut end = after + signs(after) + digits(after + signs(after));
            while matches!(self.chars.get(end), Some('e' | 'E')) {
                let start = end + 1 + signs(end + 1);
                if !self.chars.get(start).is_some_and(char::is_ascii_digit) {
                    break;
                }
                end = start + digits(start);
            }
            return Some((end, true));
        }
        match next {
            Some(digit) if digit.is_ascii_digit() => Some((after + digits(after), false)),
            None => Some((after, false)),
            Some(other) if other.is_alphanumeric() || "+-_$#. ".contains(other) => {
                Some((after, false))
            }
            Some(_) => None,
        }
    }

    /// Reads the operand that starts with a `.` that is not followed by a letter: up to two
    /// decimal points with the digits and commas around them, and an exponent.
    fn read_dot(&mut self) -> bool {
        let digits = |from: usize| self.count_while(from, is_digit_or_comma);
        let mut end = self.at + 1;
        end += digits(end);
        if self.chars.get(end) == Some(&'.') {
            end += 1;
            end += digits(end);
        }
        let numeric = self.chars[self.at..end].iter().any(char::is_ascii_digit);
        let ends_with_point = self.chars.get(end - 1) == Some(&'.');
        // An exponent needs digits, and is the only thing a letter after the digits goes on with.
        if matches!(self.chars.get(end), Some('e' | 'E')) {
            let sign = usize::from(matches!(self.chars.get(end + 1), Some('+' | '-')));
            let exponent = self.count_while(end + 1 + sign, |c| c.is_ascii_digit());
            if exponent > 0 {
                end += 1 + sign + exponent;
            }
        }
        if ends_with_point
            && self
                .chars
                .get(end)
                .is_some_and(|next| next.is_alphabetic() || "_$~:[]#\"'?".contains(*next))
        {
            return false;
        }
        if numeric {
            self.decimal_end = end;
            self.number_end = end;
        } else {
            self.mark_impure();
        }
        self.operand_or_call(self.at, end, !numeric);
        true
    }

    fn read_number_or_name(&mut self, c: char) -> bool {
        // A `.` that no letter follows, or only the `e` of an exponent that has digits.
        let exponent_follows = self.peek(1).is_some_and(|e| matches!(e, 'e' | 'E'))
            && self
                .chars
                .get(self.at + 2 + self.count_while(self.at + 2, |c| matches!(c, '+' | '-')))
                .is_some_and(char::is_ascii_digit);
        if c == '.'
            && (exponent_follows
                || !self
                    .peek(1)
                    .is_some_and(|next| next.is_alphabetic() || next == '_'))
        {
            return self.read_dot();
        }
        if let Some(digits_end) = self.number_end() {
            return self.read_number(digits_end);
        }
        self.read_name(c)
    }

    /// The length of the name that the letters after a number at `from` make of it, or 0 when
    /// they do not go on with it. `dangling_e` says that the number ends in an `e` with no digits.
    fn letters_after_number(&self, from: usize, dangling_e: bool) -> usize {
        let goes_on = self.chars.get(from).is_some_and(|first| {
            first.is_ascii_alphabetic()
                || matches!(first, '_' | '$' | '#')
                || !first.is_ascii()
                || (dangling_e && *first == '.')
        });
        if !goes_on {
            return 0;
        }
        let mut end = from;
        loop {
            end += self.count_while(end, is_name_part);
            // The text of an error goes on with the name, up to a `!`.
            if self.chars.get(end) != Some(&'#') {
                break;
            }
            end += 1;
            loop {
                end += self.count_while(end, |c| c.is_ascii_alphanumeric());
                let slash = self.chars.get(end) == Some(&'/')
                    && self
                        .chars
                        .get(end + 1)
                        .is_some_and(char::is_ascii_alphanumeric);
                if !slash {
                    break;
                }
                end += 1;
            }
            end += usize::from(self.chars.get(end) == Some(&'?'));
        }
        end - from
    }

    /// Reads the number that starts at the current place and ends, before any exponent, at
    /// `digits_end`.
    fn read_number(&mut self, digits_end: usize) -> bool {
        // A number with a comma in it is one that no letter goes on with.
        let with_comma = self.chars[self.at..digits_end].contains(&',');
        let Some((mut exponent_end, has_digits)) = self.exponent_end(digits_end) else {
            return false;
        };
        // No `e` goes on with a number that has a comma in it unless digits follow it.
        if with_comma && exponent_end == digits_end + 1 {
            exponent_end = digits_end;
        }
        let dangling_e = exponent_end == digits_end + 1;
        // Letters that follow a number make it a name, unless the number is complete.
        let letters = if with_comma || has_digits {
            0
        } else {
            self.letters_after_number(exponent_end, dangling_e)
        };
        let end = exponent_end + letters;
        if with_comma && end - self.at > 1 {
            self.comma_end = end;
        }
        if letters == 0 {
            self.number_end = end;
            if self.chars[self.at..end].contains(&'.') {
                self.decimal_end = end;
            }
        }
        if letters > 0 || dangling_e || with_comma {
            self.mark_impure();
        }
        self.operand_or_call(self.at, end, letters > 0 || with_comma);
        true
    }

    /// Reads the name that starts with `c` at the current place.
    fn read_name(&mut self, c: char) -> bool {
        if !is_name_start(c) {
            return false;
        }
        if c == '$' && self.peek(1).is_some_and(|next| !is_name_part(next)) {
            self.operand_to_end();
            return true;
        }
        let question = c == '?';
        let mut end = self.at + 1;
        loop {
            end += self.count_while(end, |c| {
                is_name_part(c) || (question && matches!(c, '#' | '?'))
            });
            // The text of the error of a reference that is lost goes on with a name.
            if self.has_lost_reference(end) {
                end += LOST_REFERENCE.len();
            } else {
                break;
            }
        }
        // A name that ends in the `!` of such an error is not one that a call can have, nor is
        // the address of a cell or the end of a range of columns.
        let name = &self.chars[self.at..end];
        let names = !is_cell_address(name)
            && self.chars[end - 1] != '!'
            && !self.ends_column_range(self.at, end);
        // The two truth values are among what an array holds, unless a call is made of them.
        let is_truth =
            (text_is(name, "TRUE") || text_is(name, "FALSE")) && self.call_paren(end).is_none();
        if !is_truth {
            self.mark_impure();
        }
        self.operand_or_call(self.at, end, names);
        true
    }

    /// Whether the name `start..end` is the letters of a column that follow the `:` of a range
    /// that starts with the letters of a column.
    fn ends_column_range(&self, start: usize, end: usize) -> bool {
        let letters = |text: &[char]| {
            (1..=3).contains(&text.len()) && text.iter().all(char::is_ascii_alphabetic)
        };
        if start == 0 || self.chars[start - 1] != ':' || !letters(&self.chars[start..end]) {
            return false;
        }
        let before = &self.chars[..start - 1];
        let from = before
            .iter()
            .rposition(|c| !c.is_ascii_alphabetic())
            .map_or(0, |at| at + 1);
        letters(&before[from..])
            && (from == 0 || !(is_name_part(before[from - 1]) || before[from - 1] == ':'))
    }

    /// Whether the text of the error of a reference that is lost is at `at`, in any case.
    fn has_lost_reference(&self, at: usize) -> bool {
        self.chars
            .get(at..at + LOST_REFERENCE.len())
            .is_some_and(|found| text_is(found, LOST_REFERENCE))
    }

    /// The place of the `(` after `AND` or `OR`, in any case, when the word starts at the current
    /// place: after an operand they are the operators of a group that follows.
    fn infix_word_paren(&self) -> Option<usize> {
        let word = self.count_while(self.at, is_name_part);
        let text = &self.chars[self.at..self.at + word];
        (text_is(text, "AND") || text_is(text, "OR"))
            .then(|| self.call_paren(self.at + word))
            .flatten()
    }

    /// Whether the `:` at the current place is one that `LibreOffice` accepts: a number that a
    /// space follows the `:` of, and an operand that starts with `-` after it, are not.
    fn colon_fits(&self) -> bool {
        let spaces = self.count_while(self.at + 1, |c| c == ' ');
        !(self.number_end == self.at && spaces > 0)
            && self.chars.get(self.at + 1 + spaces) != Some(&'-')
    }

    /// Reads at `c` where an operator is expected.
    fn read_operator(&mut self, c: char) -> bool {
        if let Some(paren) = self.infix_word_paren() {
            self.mark_impure();
            self.at = paren;
            self.operand = true;
            self.fresh = false;
            return true;
        }
        // No `[` and no `~` goes on with a number that has a comma in it.
        if self.comma_end == self.at && matches!(c, '[' | '~') {
            return false;
        }
        if c == '[' && (self.is_empty_reference() || self.is_empty_pair_at_end()) {
            self.at = self.chars.len();
            return true;
        }
        // The `:` of a number with a decimal point and the character after it, which is not a
        // space, are part of the number.
        if c == ':' && self.decimal_end == self.at && self.peek(1).is_some_and(|next| next != ' ') {
            self.mark_impure();
            self.at += 2;
            return true;
        }
        if c == ':' && !self.colon_fits() {
            return false;
        }
        match (c, self.peek(1)) {
            ('<', Some('>' | '=')) | ('>', Some('=')) => self.operator(2),
            ('+' | '-' | '*' | '/' | '^' | '&' | '=' | '<' | '>' | ':' | '!' | '~', _) => {
                self.operator(1);
            }
            ('%', _) => {
                self.mark_impure();
                self.at += 1;
            }
            (')', _) => {
                let closes = self
                    .stack
                    .pop()
                    .is_some_and(|frame| !frame.is_array() && frame.arity_fits());
                if !closes {
                    return false;
                }
                self.at += 1;
            }
            (';', _) => return self.separate_at(';'),
            ('|', _) if self.stack.last().is_some_and(Frame::is_array) => {
                return self.separate_at('|');
            }
            ('}', _) => return self.close_array(),
            _ => return false,
        }
        true
    }
}
