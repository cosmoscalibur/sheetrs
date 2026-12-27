//! The text of a formula that cannot be read, written in the other grammar as the office writes it
//! after it loads the text: the references, the separators and the names that it understands in
//! the tokens it keeps.

use crate::parse::continues_name;
use crate::{Context, Dialect, catalog, print};

/// A piece of the text of a formula.
#[derive(Debug)]
enum Token {
    Space,
    /// A text or an operator that is written as it is.
    Plain(String),
    /// A cell or a range, with the sheet it names if it names one.
    Cell {
        sheet: Option<String>,
        range: String,
    },
    /// A reference that the office does not take as such (a name, a table, an address that is no cell).
    Name(String),
    /// A reference to a sheet that the workbook has not, which the office keeps as a name in lower case.
    UnknownSheet(String),
    /// A function called by `name`, where the `(` comes next.
    Function(String),
    /// A separator of arguments (`,` or `;` in the grammar of XLSX, `;` in that of ODS).
    Argument,
    /// The separator that XLSX writes `;` and ODS `|`.
    Row,
}

fn is_name_character(character: char) -> bool {
    continues_name(character) || matches!(character, '$' | '\\')
}

/// Whether `text` is a cell address of the sheet, with or without `$`.
fn is_cell(text: &str) -> bool {
    let plain: String = text.chars().filter(|c| *c != '$').collect();
    plain.len() == text.len() - text.matches('$').count()
        && sheetrs_core::CellRef::from_a1(&plain.to_ascii_uppercase()).is_ok()
        && text.bytes().any(|byte| byte.is_ascii_digit())
}

fn is_range(text: &str) -> bool {
    match text.split_once(':') {
        Some((first, last)) => is_cell(first) && is_cell(last),
        None => is_cell(text),
    }
}

fn scan_xlsx(text: &str, sheets: &[&str]) -> Vec<Token> {
    let characters: Vec<char> = text.chars().collect();
    let reader = Reader {
        characters: &characters,
        sheets,
    };
    let mut tokens = Vec::new();
    let mut at = 0;
    while at < characters.len() {
        let character = characters[at];
        if character.is_whitespace() {
            while at < characters.len() && characters[at].is_whitespace() {
                at += 1;
            }
            tokens.push(Token::Space);
        } else if character == '"' {
            let start = at;
            at += 1;
            while at < characters.len() {
                if characters[at] == '"' {
                    if characters.get(at + 1) == Some(&'"') {
                        at += 2;
                        continue;
                    }
                    at += 1;
                    break;
                }
                at += 1;
            }
            tokens.push(Token::Plain(characters[start..at].iter().collect()));
        } else if character == ',' {
            at += 1;
            tokens.push(Token::Argument);
        } else if character == ';' {
            at += 1;
            tokens.push(Token::Row);
        } else if character.is_ascii_digit() && !is_name_start(&characters, at) {
            let start = at;
            while at < characters.len()
                && (characters[at].is_ascii_digit() || characters[at] == '.')
            {
                at += 1;
            }
            tokens.push(Token::Plain(characters[start..at].iter().collect()));
        } else if character == '#' {
            // An error that is written, as `#REF!` or `#N/A`.
            let start = at;
            at += 1;
            while at < characters.len()
                && (characters[at].is_alphanumeric() || "!?/".contains(characters[at]))
            {
                at += 1;
            }
            tokens.push(Token::Plain(characters[start..at].iter().collect()));
        } else if character == '\'' || character == '[' || is_name_character(character) {
            at = reader.scan_name(at, &mut tokens);
        } else {
            at += 1;
            tokens.push(Token::Plain(character.to_string()));
        }
    }
    tokens
}

/// Whether the digits at `at` start a name (`1abc!A1`) and not a number.
fn is_name_start(characters: &[char], at: usize) -> bool {
    let end = characters[at..]
        .iter()
        .position(|c| !is_name_character(*c))
        .map_or(characters.len(), |length| at + length);
    characters[at..end].iter().any(|c| c.is_alphabetic()) && characters.get(end) == Some(&'!')
}

/// The characters of a text in the grammar of XLSX, read from the start of a name.
struct Reader<'a> {
    characters: &'a [char],
    sheets: &'a [&'a str],
}

impl Reader<'_> {
    fn text(&self, from: usize, to: usize) -> String {
        self.characters[from..to.min(self.characters.len())]
            .iter()
            .collect()
    }

    fn is_at(&self, at: usize, character: char) -> bool {
        self.characters.get(at) == Some(&character)
    }

    /// Where the run of characters that `accepts` that starts at `at` ends.
    fn run(&self, mut at: usize, accepts: impl Fn(char) -> bool) -> usize {
        while at < self.characters.len() && accepts(self.characters[at]) {
            at += 1;
        }
        at
    }

    /// Reads the name, sheet, reference or call that starts at `at` and returns where it ends.
    fn scan_name(&self, at: usize, tokens: &mut Vec<Token>) -> usize {
        let start = at;
        match self.characters[at] {
            '\'' => {
                let (name, end) = self.quoted_sheet(at);
                if self.is_at(end, '!') {
                    self.sheet_reference(start, &name, end, tokens)
                } else {
                    // A quoted name that no `!` follows is written as it is.
                    tokens.push(Token::Plain(self.text(start, end)));
                    end
                }
            }
            // A workbook in brackets: the rest of the name goes on to its `!` and its address.
            '[' if !self.characters[at..].starts_with(&['[', '#']) => {
                let end = self.run(at, |c| c != ']') + 1;
                let end = self.run(end, |c| is_name_character(c) || c == '!');
                tokens.push(Token::Name(self.text(start, end).to_lowercase()));
                end
            }
            _ => self.scan_word(start, tokens),
        }
    }

    /// The name inside the quotes that start at `at` and where they end.
    fn quoted_sheet(&self, mut at: usize) -> (String, usize) {
        let mut name = String::new();
        at += 1;
        while at < self.characters.len() {
            if self.characters[at] == '\'' {
                if self.is_at(at + 1, '\'') {
                    name.push('\'');
                    at += 2;
                    continue;
                }
                return (name, at + 1);
            }
            name.push(self.characters[at]);
            at += 1;
        }
        (name, at)
    }

    fn scan_word(&self, start: usize, tokens: &mut Vec<Token>) -> usize {
        let at = self.run(start, is_name_character);
        let word = self.text(start, at);
        if self.is_at(at, '!') {
            return self.sheet_reference(start, &word, at, tokens);
        }
        if self.is_at(at, '(') {
            tokens.push(Token::Function(word));
            return at;
        }
        if self.is_at(at, '[') {
            return self.table(start, at, tokens);
        }
        if is_cell(&word) {
            return self.cell(start, at, word, tokens);
        }
        tokens.push(
            if word.eq_ignore_ascii_case("TRUE") || word.eq_ignore_ascii_case("FALSE") {
                Token::Plain(word)
            } else {
                Token::Name(word.to_lowercase())
            },
        );
        at
    }

    /// A table: the name and the brackets after it are one name.
    fn table(&self, start: usize, mut at: usize, tokens: &mut Vec<Token>) -> usize {
        let mut depth = 0_usize;
        while at < self.characters.len() {
            match self.characters[at] {
                '[' => depth += 1,
                ']' => {
                    depth = depth.saturating_sub(1);
                    if depth == 0 {
                        at += 1;
                        if self.is_at(at, '[') {
                            continue;
                        }
                        break;
                    }
                }
                _ => {}
            }
            at += 1;
        }
        tokens.push(Token::Name(table_name(&self.text(start, at))));
        at
    }

    /// A cell that no sheet goes before, alone or as the first end of a range; a `:` and a name that is
    /// no cell after it make one name.
    fn cell(&self, start: usize, at: usize, word: String, tokens: &mut Vec<Token>) -> usize {
        if self.is_at(at, ':') {
            let end = self.run(at + 1, is_name_character);
            let second = self.text(at + 1, end);
            if is_cell(&second) {
                tokens.push(Token::Cell {
                    sheet: None,
                    range: format!("{word}:{second}"),
                });
                return end;
            }
            if !second.is_empty() && !second.bytes().all(|byte| byte.is_ascii_digit()) {
                tokens.push(Token::Name(self.text(start, end).to_lowercase()));
                return end;
            }
        }
        tokens.push(Token::Cell {
            sheet: None,
            range: word,
        });
        at
    }

    /// The reference that follows the sheet `sheet`, whose `!` is at `bang`.
    fn sheet_reference(
        &self,
        start: usize,
        sheet: &str,
        bang: usize,
        tokens: &mut Vec<Token>,
    ) -> usize {
        let end = self.run(bang + 1, |c| is_name_character(c) || c == ':');
        let range = self.text(bang + 1, end);
        let find = |name: &str| {
            self.sheets
                .iter()
                .find(|candidate| candidate.eq_ignore_ascii_case(name))
                .copied()
        };
        let known = find(sheet);
        // `'S1:S3'!A1`, the run of sheets of a 3D reference between one pair of quotes.
        let is_run = sheet
            .split_once(':')
            .is_some_and(|(first, last)| find(first).is_some() && find(last).is_some());
        match known {
            Some(name) if is_range(&range) => tokens.push(Token::Cell {
                sheet: Some(name.to_owned()),
                range,
            }),
            found => {
                let lower = self.text(start, end).to_lowercase();
                // Between two `:` the name is part of a range of sheets, which is read as it is written.
                let joined = start
                    .checked_sub(1)
                    .is_some_and(|before| self.characters[before] == ':')
                    || self.is_at(end, ':');
                tokens.push(if found.is_some() || joined || is_run {
                    Token::Name(lower)
                } else {
                    Token::UnknownSheet(lower)
                });
            }
        }
        end
    }
}

/// A table reference as ODS keeps it: in lower case, and a special item (`[[#This Row],[Col]]`)
/// without its first brackets and with `;` between its parts.
fn table_name(name: &str) -> String {
    let lower = name.to_lowercase();
    match lower.split_once("[[#") {
        Some((table, rest)) => format!("{table}#{}", rest.replace("],[", "];[")),
        None => lower,
    }
}

fn scan_ods(text: &str, sheets: &[&str]) -> Vec<Token> {
    let characters: Vec<char> = text.chars().collect();
    let mut tokens = Vec::new();
    let mut at = 0;
    while at < characters.len() {
        let character = characters[at];
        if character.is_whitespace() {
            while at < characters.len() && characters[at].is_whitespace() {
                at += 1;
            }
            tokens.push(Token::Space);
        } else if character == '"' {
            let start = at;
            at += 1;
            while at < characters.len() {
                if characters[at] == '"' {
                    if characters.get(at + 1) == Some(&'"') {
                        at += 2;
                        continue;
                    }
                    at += 1;
                    break;
                }
                at += 1;
            }
            tokens.push(Token::Plain(characters[start..at].iter().collect()));
        } else if character == ';' {
            at += 1;
            tokens.push(Token::Argument);
        } else if character == '[' {
            let start = at;
            let mut depth = 0_usize;
            while at < characters.len() {
                match characters[at] {
                    '[' => depth += 1,
                    ']' => {
                        depth -= 1;
                        if depth == 0 {
                            at += 1;
                            break;
                        }
                    }
                    _ => {}
                }
                at += 1;
            }
            let inside: String = characters[start + 1..at.saturating_sub(1).max(start + 1)]
                .iter()
                .collect();
            tokens.push(match kept_range(&inside, sheets) {
                Some(text) => Token::Plain(text),
                None => ods_reference(&inside, sheets),
            });
        } else if character.is_ascii_digit() {
            let start = at;
            while at < characters.len()
                && (characters[at].is_ascii_digit() || characters[at] == '.')
            {
                at += 1;
            }
            tokens.push(Token::Plain(characters[start..at].iter().collect()));
        } else if is_name_character(character) {
            let start = at;
            while at < characters.len() && is_name_character(characters[at]) {
                at += 1;
            }
            let word: String = characters[start..at].iter().collect();
            if characters.get(at) == Some(&'(') {
                tokens.push(Token::Function(word));
            } else if word.eq_ignore_ascii_case("TRUE") || word.eq_ignore_ascii_case("FALSE") {
                tokens.push(Token::Plain(word));
            } else {
                tokens.push(Token::Name(word.to_lowercase()));
            }
        } else {
            at += 1;
            tokens.push(Token::Plain(character.to_string()));
        }
    }
    tokens
}

/// The text that a bracket range of a sheet that is not there stands for.
fn kept_range(inside: &str, sheets: &[&str]) -> Option<String> {
    let context = Context {
        names: &[],
        sheets: Some(sheets),
    };
    let read = crate::parse(&format!("[{inside}]"), Dialect::OpenFormula, context).ok()?;
    match read.kind {
        crate::ast::Kind::Name { text, .. } => Some(text),
        _ => None,
    }
}

/// What is inside the brackets of a reference of ODS: `.A1`, `.A1:.B2` or `$Sheet.A1`.
fn ods_reference(inside: &str, sheets: &[&str]) -> Token {
    let closed: Vec<char> = inside.chars().chain([']']).collect();
    if crate::parse::lost_reference(&closed) == Some(closed.len()) {
        return Token::Name("#REF!".to_owned());
    }
    let plain = |text: &str| text.trim_start_matches('.').to_owned();
    if let Some(rest) = inside.strip_prefix('$') {
        let (sheet, cell) = match rest.strip_prefix('\'') {
            Some(quoted) => match quoted.split_once("'.") {
                Some((sheet, cell)) => (sheet.replace("''", "'"), cell),
                None => return Token::Name(format!("[{inside}]")),
            },
            None => match rest.split_once('.') {
                Some((sheet, cell)) => (sheet.to_owned(), cell),
                None => return Token::Name(format!("[{inside}]")),
            },
        };
        let known = sheets
            .iter()
            .find(|candidate| candidate.eq_ignore_ascii_case(&sheet));
        let range = cell.split(':').map(plain).collect::<Vec<_>>().join(":");
        return match known {
            Some(name) if is_range(&range) => Token::Cell {
                sheet: Some((*name).to_owned()),
                range,
            },
            Some(_) => Token::Name(format!("[{inside}]")),
            None => Token::UnknownSheet("#REF!".to_owned()),
        };
    }
    let range = inside.split(':').map(plain).collect::<Vec<_>>().join(":");
    if is_range(&range) {
        Token::Cell { sheet: None, range }
    } else {
        Token::Name(format!("[{inside}]"))
    }
}

/// Whether `body` has a reference to a sheet that the workbook has not, which the office takes as a name that is not
/// found and keeps as the text it was written in.
pub(crate) fn names_unknown_sheet(body: &str, from: Dialect, context: Context<'_>) -> bool {
    let Some(sheets) = context.sheets else {
        return false;
    };
    let tokens = match from {
        Dialect::Ooxml => scan_xlsx(body, sheets),
        Dialect::OpenFormula => scan_ods(body, sheets),
    };
    tokens
        .iter()
        .any(|token| matches!(token, Token::UnknownSheet(_)))
}

/// Where the arguments of a call that is open stand.
struct Open {
    function: Option<String>,
    arguments: usize,
    content: bool,
}

/// The text that is being written in the grammar `to`, from tokens in the grammar `from`.
struct Writer {
    from: Dialect,
    to: Dialect,
    out: String,
    open: Vec<Open>,
    operand_before: bool,
    pending_space: bool,
}

impl Writer {
    fn mark_content(&mut self) {
        if let Some(frame) = self.open.last_mut() {
            frame.content = true;
        }
    }

    /// Writes the token at `at` of `tokens`.
    fn write(&mut self, tokens: &[Token], at: usize) {
        let token = &tokens[at];
        let starts_operand = match token {
            Token::Cell { .. } | Token::Name(_) | Token::UnknownSheet(_) | Token::Function(_) => {
                true
            }
            Token::Plain(text) => {
                text.starts_with(|c: char| c.is_alphanumeric() || c == '"' || c == '(')
            }
            _ => false,
        };
        if self.pending_space {
            self.pending_space = false;
            // The space between two operands is the intersection, which ODS writes `!`.
            let between = self.operand_before
                && starts_operand
                && self.from == Dialect::Ooxml
                && self.to == Dialect::OpenFormula;
            self.out.push(if between { '!' } else { ' ' });
        }
        match token {
            Token::Space => {
                self.pending_space = true;
                return;
            }
            Token::Plain(text) => self.write_plain(tokens, at, text),
            Token::Cell { sheet, range } => {
                self.mark_content();
                self.out
                    .push_str(&write_cell(sheet.as_deref(), range, self.to));
            }
            Token::Name(name) | Token::UnknownSheet(name) => {
                self.mark_content();
                self.out.push_str(name);
            }
            Token::Function(name) => self.out.push_str(&write_function(name, self.from, self.to)),
            Token::Argument => {
                if let Some(frame) = self.open.last_mut() {
                    frame.arguments += 1;
                    frame.content = false;
                }
                self.out
                    .push(if self.to == Dialect::Ooxml { ',' } else { ';' });
            }
            Token::Row => self.out.push(if self.to == Dialect::OpenFormula {
                '|'
            } else {
                ';'
            }),
        }
        self.operand_before = match token {
            Token::Plain(text) => !matches!(
                text.as_str(),
                "+" | "-" | "*" | "/" | "^" | "&" | "=" | "<" | ">" | ":" | "(" | "%"
            ),
            Token::Cell { .. } | Token::Name(_) | Token::UnknownSheet(_) | Token::Function(_) => {
                true
            }
            _ => false,
        };
    }

    fn write_plain(&mut self, tokens: &[Token], at: usize, text: &str) {
        match text {
            "(" => {
                let function = match at.checked_sub(1).and_then(|before| tokens.get(before)) {
                    Some(Token::Function(name)) => Some(name.clone()),
                    _ => None,
                };
                self.open.push(Open {
                    function,
                    arguments: 0,
                    content: false,
                });
            }
            ")" => {
                self.open.pop();
                self.mark_content();
            }
            _ => self.mark_content(),
        }
        self.out.push_str(text);
    }

    /// Closes the parentheses left open; a call that XLSX needs more arguments for is given zeros.
    fn close(&mut self) {
        while let Some(frame) = self.open.pop() {
            if self.to == Dialect::Ooxml
                && let Some(name) = &frame.function
                && let Some(needed) =
                    known_function(name, self.from).and_then(catalog::arguments_needed)
            {
                let given = if frame.arguments == 0 && !frame.content {
                    0
                } else {
                    frame.arguments + 1
                };
                for position in given..needed {
                    if position > 0 {
                        self.out.push(',');
                    }
                    self.out.push('0');
                }
            }
            self.out.push(')');
            // The call that was closed is an argument of the one it is in.
            self.mark_content();
        }
    }
}

/// Writes the text `body`, which cannot be read and is in the grammar `from`, in the grammar `to`.
pub(crate) fn translate_unreadable(
    body: &str,
    from: Dialect,
    to: Dialect,
    context: Context<'_>,
) -> String {
    let sheets: &[&str] = context.sheets.unwrap_or(&[]);
    let tokens = match from {
        Dialect::Ooxml => scan_xlsx(body, sheets),
        Dialect::OpenFormula => scan_ods(body, sheets),
    };
    let mut writer = Writer {
        from,
        to,
        out: String::new(),
        open: Vec::new(),
        operand_before: false,
        pending_space: false,
    };
    for at in 0..tokens.len() {
        writer.write(&tokens, at);
    }
    writer.close();
    writer.out
}

fn write_cell(sheet: Option<&str>, range: &str, to: Dialect) -> String {
    let upper = range.to_ascii_uppercase();
    match (to, sheet) {
        (Dialect::OpenFormula, None) => {
            let parts: Vec<String> = upper.split(':').map(|part| format!(".{part}")).collect();
            format!("[{}]", parts.join(":"))
        }
        (Dialect::OpenFormula, Some(sheet)) => {
            let parts: Vec<String> = upper.split(':').map(|part| format!(".{part}")).collect();
            format!(
                "[${}{}]",
                format_args!("'{}'", sheet.replace('\'', "''")),
                parts.join(":")
            )
        }
        (Dialect::Ooxml, None) => upper,
        (Dialect::Ooxml, Some(sheet)) => format!("{}!{upper}", print::sheet_name(sheet)),
    }
}

/// The name of the function in the grammar `to`: known functions are written as that grammar
/// names them, and the others in lower case.
fn write_function(name: &str, from: Dialect, to: Dialect) -> String {
    match known_function(name, from) {
        Some(internal) => match to {
            Dialect::Ooxml => catalog::to_xlsx(internal),
            Dialect::OpenFormula => catalog::to_ods(internal),
        }
        .map_or_else(|| name.to_owned(), str::to_owned),
        None => name.to_lowercase(),
    }
}

/// The name in `LibreOffice` of the function `name` of the grammar `from`, if it is known.
fn known_function(name: &str, from: Dialect) -> Option<&'static str> {
    match from {
        Dialect::Ooxml => catalog::from_xlsx(name),
        Dialect::OpenFormula => catalog::from_ods(name),
    }
}
