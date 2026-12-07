//! `FILTERXML`: the first node or value that an `XPath` 1.0 expression selects in a document.

use sheetrs_core::{ErrorKind, Value};

use super::{Args, Operand, Run, error, number, string, text};
use crate::eval::same;

/// The number of arguments and the calculation of the function called `name`, when it is
/// `FILTERXML`.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    (name == "FILTERXML").then_some((2, 2, filter_xml as Run))
}

pub(super) fn analysis(name: &str) -> bool {
    name == "FILTERXML"
}

fn filter_xml(args: &mut Args<'_, '_>) -> Operand {
    let (xml, path) = match (text(args, 0), text(args, 1)) {
        (Ok(xml), Ok(path)) => (xml, path),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    let (Some(document), Some(expression)) = (Document::parse(&xml), Parser::parse(&path)) else {
        return error(ErrorKind::Value);
    };
    match expression.evaluate(&document) {
        Answer::Nodes(nodes) => match nodes.first() {
            Some(node) => string(document.string_value(*node)),
            None => error(ErrorKind::Na),
        },
        Answer::Number(n) => number(n),
        Answer::Text(t) => string(t),
        Answer::Bool(flag) => Operand::Scalar(Value::Bool(flag)),
    }
}

/// A node of the document: its place in the arena, with the attribute of an element when there is
/// one.
#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Debug)]
struct NodeRef {
    index: usize,
    attribute: Option<usize>,
}

enum Kind {
    Root,
    Element {
        name: String,
        namespace: Option<String>,
        attributes: Vec<(String, String)>,
    },
    Text(String),
}

struct Node {
    kind: Kind,
    parent: Option<usize>,
    children: Vec<usize>,
}

struct Document {
    nodes: Vec<Node>,
    /// The attributes that the document type declares of the type `ID`, as (element, attribute).
    ids: Vec<(String, String)>,
}

impl Document {
    /// Reads a document; `None` when it is not well formed.
    fn parse(source: &str) -> Option<Self> {
        let mut document = Self {
            nodes: vec![Node {
                kind: Kind::Root,
                parent: None,
                children: Vec::new(),
            }],
            ids: Vec::new(),
        };
        let chars: Vec<char> = source.chars().collect();
        let mut at = 0;
        let mut open: Vec<(usize, String)> = Vec::new();
        let mut scopes: Vec<Vec<(String, String)>> = vec![Vec::new()];
        let mut roots = 0;
        while at < chars.len() {
            if chars[at] == '<' {
                let rest: String = chars[at..].iter().take(9).collect();
                if rest.starts_with("<!--") {
                    at = find_after(&chars, at, "-->")?;
                } else if rest.starts_with("<![CDATA[") {
                    let end = find_after(&chars, at, "]]>")?;
                    let data: String = chars[at + 9..end - 3].iter().collect();
                    document.add_text(open.last()?.0, data);
                    at = end;
                } else if rest.starts_with("<?") {
                    at = find_after(&chars, at, "?>")?;
                } else if rest.starts_with("<!DOCTYPE") {
                    let (end, ids) = read_doctype(&chars, at)?;
                    document.ids = ids;
                    at = end;
                } else if rest.starts_with("<!") {
                    at = find_after(&chars, at, ">")?;
                } else if rest.starts_with("</") {
                    let end = find_after(&chars, at, ">")?;
                    let name: String = chars[at + 2..end - 1].iter().collect();
                    let (_, expected) = open.pop()?;
                    scopes.pop();
                    if name.trim() != expected {
                        return None;
                    }
                    at = end;
                } else {
                    let Tag {
                        end,
                        name,
                        attributes,
                        empty,
                    } = read_tag(&chars, at)?;
                    let mut scope = scopes.last()?.clone();
                    for (key, value) in &attributes {
                        if key == "xmlns" {
                            scope.push((String::new(), value.clone()));
                        } else if let Some(prefix) = key.strip_prefix("xmlns:") {
                            scope.push((prefix.to_owned(), value.clone()));
                        }
                    }
                    let prefix = name.split_once(':').map_or("", |(p, _)| p);
                    let namespace = scope
                        .iter()
                        .rev()
                        .find(|(p, _)| p == prefix)
                        .map(|(_, uri)| uri.clone())
                        .filter(|uri| !uri.is_empty());
                    let parent = open.last().map_or(0, |(index, _)| *index);
                    if open.is_empty() {
                        roots += 1;
                    }
                    let index = document.nodes.len();
                    document.nodes.push(Node {
                        kind: Kind::Element {
                            name: name.clone(),
                            namespace,
                            attributes: attributes
                                .into_iter()
                                .filter(|(k, _)| k != "xmlns" && !k.starts_with("xmlns:"))
                                .collect(),
                        },
                        parent: Some(parent),
                        children: Vec::new(),
                    });
                    document.nodes[parent].children.push(index);
                    if !empty {
                        open.push((index, name));
                        scopes.push(scope);
                    }
                    at = end;
                }
            } else {
                let start = at;
                while at < chars.len() && chars[at] != '<' {
                    at += 1;
                }
                let raw: String = chars[start..at].iter().collect();
                match open.last() {
                    Some((parent, _)) => document.add_text(*parent, decode(&raw)?),
                    None if raw.trim().is_empty() => {}
                    None => return None,
                }
            }
        }
        (open.is_empty() && roots == 1).then_some(document)
    }

    fn add_text(&mut self, parent: usize, data: String) {
        if data.is_empty() {
            return;
        }
        let index = self.nodes.len();
        self.nodes.push(Node {
            kind: Kind::Text(data),
            parent: Some(parent),
            children: Vec::new(),
        });
        self.nodes[parent].children.push(index);
    }

    fn string_value(&self, node: NodeRef) -> String {
        if let Some(attribute) = node.attribute {
            return match &self.nodes[node.index].kind {
                Kind::Element { attributes, .. } => attributes[attribute].1.clone(),
                _ => String::new(),
            };
        }
        match &self.nodes[node.index].kind {
            Kind::Text(data) => data.clone(),
            _ => self.nodes[node.index]
                .children
                .iter()
                .map(|child| {
                    self.string_value(NodeRef {
                        index: *child,
                        attribute: None,
                    })
                })
                .collect(),
        }
    }

    /// The elements whose attribute of the type `ID` is one of the words of `wanted`, in document order.
    fn elements_with_id(&self, wanted: &str) -> Vec<NodeRef> {
        let words: Vec<&str> = wanted.split_whitespace().collect();
        (0..self.nodes.len())
            .filter(|index| match &self.nodes[*index].kind {
                Kind::Element {
                    name, attributes, ..
                } => attributes.iter().any(|(key, value)| {
                    self.ids
                        .iter()
                        .any(|(element, id)| element == name && id == key)
                        && words.contains(&value.as_str())
                }),
                _ => false,
            })
            .map(|index| NodeRef {
                index,
                attribute: None,
            })
            .collect()
    }

    /// Whether the language of `node`, the `xml:lang` of the nearest element that has one, is `wanted`
    /// or a variant of it (`en-US` for `en`), whatever the case.
    fn is_language(&self, node: NodeRef, wanted: &str) -> bool {
        let mut at = Some(node.index);
        while let Some(index) = at {
            if let Kind::Element { attributes, .. } = &self.nodes[index].kind
                && let Some((_, language)) = attributes.iter().find(|(key, _)| key == "xml:lang")
            {
                let (language, wanted) = (language.to_lowercase(), wanted.to_lowercase());
                return language == wanted
                    || language
                        .strip_prefix(&wanted)
                        .is_some_and(|rest| rest.starts_with('-'));
            }
            at = self.nodes[index].parent;
        }
        false
    }

    fn descendants(&self, index: usize, out: &mut Vec<usize>) {
        for child in &self.nodes[index].children {
            out.push(*child);
            self.descendants(*child, out);
        }
    }
}

/// Reads a document type declaration from `at`: where it ends and the attributes that its internal
/// subset declares of the type `ID`, as (element, attribute).
fn read_doctype(chars: &[char], at: usize) -> Option<(usize, Vec<(String, String)>)> {
    let mut ids = Vec::new();
    let mut i = at + "<!DOCTYPE".len();
    let mut quote: Option<char> = None;
    while i < chars.len() {
        let c = chars[i];
        match (quote, c) {
            (Some(q), c) if c == q => quote = None,
            (Some(_), _) => {}
            (None, '"' | '\'') => quote = Some(c),
            (None, '>') => return Some((i + 1, ids)),
            (None, '[') => {
                // The internal subset runs to the `]` that closes it.
                i += 1;
                while i < chars.len() && chars[i] != ']' {
                    if chars[i..].starts_with(&['<', '!', '-', '-']) {
                        i = find_after(chars, i, "-->")?;
                    } else if chars[i..].starts_with(&['<', '!', 'A', 'T', 'T', 'L', 'I', 'S', 'T']) {
                        let end = find_after(chars, i, ">")?;
                        let body: String = chars[i + "<!ATTLIST".len()..end - 1].iter().collect();
                        ids.extend(id_attributes(&body));
                        i = end;
                    } else if chars[i] == '<' {
                        i = find_after(chars, i, ">")?;
                    } else {
                        i += 1;
                    }
                }
            }
            _ => {}
        }
        i += 1;
    }
    None
}

/// The attributes of the type `ID` in the body of an attribute list declaration.
fn id_attributes(body: &str) -> Vec<(String, String)> {
    let mut tokens: Vec<String> = Vec::new();
    let chars: Vec<char> = body.chars().collect();
    let mut i = 0;
    while i < chars.len() {
        if chars[i].is_whitespace() {
            i += 1;
        } else if matches!(chars[i], '"' | '\'' | '(') {
            let close = if chars[i] == '(' { ')' } else { chars[i] };
            let start = i;
            i += 1;
            while i < chars.len() && chars[i] != close {
                i += 1;
            }
            i += 1;
            tokens.push(chars[start..i.min(chars.len())].iter().collect());
        } else {
            let start = i;
            while i < chars.len() && !chars[i].is_whitespace() {
                i += 1;
            }
            tokens.push(chars[start..i].iter().collect());
        }
    }
    let mut found = Vec::new();
    let mut rest = tokens.into_iter();
    let Some(element) = rest.next() else {
        return found;
    };
    while let (Some(name), Some(kind), Some(default)) = (rest.next(), rest.next(), rest.next()) {
        if default == "#FIXED" {
            rest.next();
        }
        if kind == "ID" {
            found.push((element.clone(), name));
        }
    }
    found
}

/// The index after the first `marker` found from `from`.
fn find_after(chars: &[char], from: usize, marker: &str) -> Option<usize> {
    let marker: Vec<char> = marker.chars().collect();
    (from..chars.len())
        .find(|&i| chars[i..].starts_with(&marker))
        .map(|i| i + marker.len())
}

/// Reads an opening tag: where it ends, its name, its attributes and whether it is empty.
/// An opening tag.
struct Tag {
    /// Where the text after the tag starts.
    end: usize,
    name: String,
    attributes: Vec<(String, String)>,
    empty: bool,
}

fn read_tag(chars: &[char], at: usize) -> Option<Tag> {
    let mut i = at + 1;
    let word = |i: &mut usize| {
        let start = *i;
        while *i < chars.len()
            && !chars[*i].is_whitespace()
            && !matches!(chars[*i], '>' | '/' | '=')
        {
            *i += 1;
        }
        chars[start..*i].iter().collect::<String>()
    };
    let name = word(&mut i);
    if name.is_empty() {
        return None;
    }
    let mut attributes = Vec::new();
    loop {
        while i < chars.len() && chars[i].is_whitespace() {
            i += 1;
        }
        match chars.get(i)? {
            '>' => {
                return Some(Tag {
                    end: i + 1,
                    name,
                    attributes,
                    empty: false,
                });
            }
            '/' => {
                return (chars.get(i + 1) == Some(&'>')).then_some(Tag {
                    end: i + 2,
                    name,
                    attributes,
                    empty: true,
                });
            }
            _ => {
                let key = word(&mut i);
                while chars.get(i)?.is_whitespace() {
                    i += 1;
                }
                if chars.get(i) != Some(&'=') || key.is_empty() {
                    return None;
                }
                i += 1;
                while chars.get(i)?.is_whitespace() {
                    i += 1;
                }
                let quote = *chars.get(i)?;
                if quote != '"' && quote != '\'' {
                    return None;
                }
                let end = (i + 1..chars.len()).find(|&j| chars[j] == quote)?;
                let raw: String = chars[i + 1..end].iter().collect();
                attributes.push((key, decode(&raw)?));
                i = end + 1;
            }
        }
    }
}

/// The text with its character references and predefined entities replaced.
fn decode(raw: &str) -> Option<String> {
    let mut out = String::with_capacity(raw.len());
    let mut rest = raw;
    while let Some(at) = rest.find('&') {
        out.push_str(&rest[..at]);
        let end = rest[at..].find(';')? + at;
        let entity = &rest[at + 1..end];
        match entity {
            "lt" => out.push('<'),
            "gt" => out.push('>'),
            "amp" => out.push('&'),
            "quot" => out.push('"'),
            "apos" => out.push('\''),
            _ => {
                let code = if let Some(hex) = entity.strip_prefix("#x") {
                    u32::from_str_radix(hex, 16).ok()?
                } else {
                    entity.strip_prefix('#')?.parse().ok()?
                };
                out.push(char::from_u32(code)?);
            }
        }
        rest = &rest[end + 1..];
    }
    out.push_str(rest);
    Some(out)
}

#[derive(Clone, Copy, PartialEq, Debug)]
enum Axis {
    Child,
    Descendant,
    DescendantOrSelf,
    Parent,
    Ancestor,
    AncestorOrSelf,
    FollowingSibling,
    PrecedingSibling,
    Following,
    Preceding,
    Itself,
    Attribute,
}

#[derive(Clone, Debug)]
enum Test {
    Name(String),
    Any,
    Node,
    Text,
}

#[derive(Clone, Debug)]
struct Step {
    axis: Axis,
    test: Test,
    predicates: Vec<Expr>,
}

#[derive(Clone, Debug)]
enum Expr {
    Number(f64),
    Literal(String),
    Path {
        absolute: bool,
        start: Option<Box<Expr>>,
        steps: Vec<Step>,
    },
    Filter(Box<Expr>, Vec<Expr>),
    Call(String, Vec<Expr>),
    Binary(String, Box<Expr>, Box<Expr>),
    Negate(Box<Expr>),
    Union(Box<Expr>, Box<Expr>),
}

/// What an expression stands for.
enum Answer {
    Nodes(Vec<NodeRef>),
    Number(f64),
    Text(String),
    Bool(bool),
}

#[derive(Clone, Debug, PartialEq)]
enum Token {
    Name(String),
    Number(f64),
    Literal(String),
    Op(String),
}

fn tokenize(source: &str) -> Option<Vec<Token>> {
    let chars: Vec<char> = source.chars().collect();
    let mut tokens: Vec<Token> = Vec::new();
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i];
        if c.is_whitespace() {
            i += 1;
        } else if c.is_ascii_digit()
            || (c == '.' && chars.get(i + 1).is_some_and(char::is_ascii_digit))
        {
            let start = i;
            while i < chars.len() && (chars[i].is_ascii_digit() || chars[i] == '.') {
                i += 1;
            }
            let digits: String = chars[start..i].iter().collect();
            tokens.push(Token::Number(digits.parse().ok()?));
        } else if c == '"' || c == '\'' {
            let end = (i + 1..chars.len()).find(|&j| chars[j] == c)?;
            tokens.push(Token::Literal(chars[i + 1..end].iter().collect()));
            i = end + 1;
        } else if c.is_alphabetic() || c == '_' {
            let start = i;
            while i < chars.len()
                && (chars[i].is_alphanumeric() || matches!(chars[i], '_' | '-' | '.' | ':'))
            {
                // `axis::` ends the name before the double colon.
                if chars[i] == ':' && chars.get(i + 1) == Some(&':') {
                    break;
                }
                i += 1;
            }
            tokens.push(Token::Name(chars[start..i].iter().collect()));
        } else {
            let two: String = chars[i..].iter().take(2).collect();
            let op = match two.as_str() {
                "//" | "::" | "!=" | "<=" | ">=" | ".." => two,
                _ => c.to_string(),
            };
            if !"/@()[],|+-*=<>.:!".contains(c) {
                return None;
            }
            i += op.chars().count();
            tokens.push(Token::Op(op));
        }
    }
    Some(tokens)
}

struct Parser {
    tokens: Vec<Token>,
    at: usize,
}

impl Parser {
    fn parse(source: &str) -> Option<Expr> {
        let mut parser = Self {
            tokens: tokenize(source)?,
            at: 0,
        };
        let expression = parser.or()?;
        (parser.at == parser.tokens.len()).then_some(expression)
    }

    fn peek(&self) -> Option<&Token> {
        self.tokens.get(self.at)
    }

    fn eat_op(&mut self, op: &str) -> bool {
        if matches!(self.peek(), Some(Token::Op(o)) if o == op) {
            self.at += 1;
            true
        } else {
            false
        }
    }

    /// Whether the previous token ends an operand, so that a `*` or a name is an operator.
    fn after_operand(&self) -> bool {
        match self.tokens.get(self.at.wrapping_sub(1)) {
            Some(Token::Number(_) | Token::Literal(_) | Token::Name(_)) => self.at > 0,
            Some(Token::Op(o)) => matches!(o.as_str(), ")" | "]" | "." | ".."),
            None => false,
        }
    }

    fn binary_level(
        &mut self,
        operators: &[&str],
        next: fn(&mut Self) -> Option<Expr>,
    ) -> Option<Expr> {
        let mut left = next(self)?;
        loop {
            let found = match self.peek() {
                Some(Token::Op(o)) if operators.contains(&o.as_str()) => Some(o.clone()),
                Some(Token::Name(n)) if operators.contains(&n.as_str()) && self.after_operand() => {
                    Some(n.clone())
                }
                _ => None,
            };
            let Some(op) = found else {
                return Some(left);
            };
            self.at += 1;
            let right = next(self)?;
            left = Expr::Binary(op, Box::new(left), Box::new(right));
        }
    }

    fn or(&mut self) -> Option<Expr> {
        self.binary_level(&["or"], Self::and)
    }

    fn and(&mut self) -> Option<Expr> {
        self.binary_level(&["and"], Self::equality)
    }

    fn equality(&mut self) -> Option<Expr> {
        self.binary_level(&["=", "!="], Self::relational)
    }

    fn relational(&mut self) -> Option<Expr> {
        self.binary_level(&["<", "<=", ">", ">="], Self::additive)
    }

    fn additive(&mut self) -> Option<Expr> {
        self.binary_level(&["+", "-"], Self::multiplicative)
    }

    fn multiplicative(&mut self) -> Option<Expr> {
        self.binary_level(&["*", "div", "mod"], Self::unary)
    }

    fn unary(&mut self) -> Option<Expr> {
        if self.eat_op("-") {
            return Some(Expr::Negate(Box::new(self.unary()?)));
        }
        self.union()
    }

    fn union(&mut self) -> Option<Expr> {
        let mut left = self.path()?;
        while self.eat_op("|") {
            let right = self.path()?;
            left = Expr::Union(Box::new(left), Box::new(right));
        }
        Some(left)
    }

    fn path(&mut self) -> Option<Expr> {
        let starts_path = match self.peek()? {
            Token::Op(o) => matches!(o.as_str(), "/" | "//" | "@" | ".." | "." | "*"),
            Token::Name(n) => {
                let call = matches!(self.tokens.get(self.at + 1), Some(Token::Op(o)) if o == "(");
                !call || matches!(n.as_str(), "text" | "node" | "comment")
            }
            _ => false,
        };
        if starts_path {
            return self.location(None);
        }
        let mut base = self.primary()?;
        let mut predicates = Vec::new();
        while self.eat_op("[") {
            predicates.push(self.or()?);
            if !self.eat_op("]") {
                return None;
            }
        }
        if !predicates.is_empty() {
            base = Expr::Filter(Box::new(base), predicates);
        }
        if matches!(self.peek(), Some(Token::Op(o)) if o == "/" || o == "//") {
            return self.location(Some(Box::new(base)));
        }
        Some(base)
    }

    fn primary(&mut self) -> Option<Expr> {
        match self.tokens.get(self.at)?.clone() {
            Token::Number(n) => {
                self.at += 1;
                Some(Expr::Number(n))
            }
            Token::Literal(l) => {
                self.at += 1;
                Some(Expr::Literal(l))
            }
            Token::Op(o) if o == "(" => {
                self.at += 1;
                let inner = self.or()?;
                self.eat_op(")").then_some(inner)
            }
            Token::Name(name) => {
                self.at += 1;
                if !self.eat_op("(") {
                    return None;
                }
                let mut arguments = Vec::new();
                if !self.eat_op(")") {
                    loop {
                        arguments.push(self.or()?);
                        if self.eat_op(")") {
                            break;
                        }
                        if !self.eat_op(",") {
                            return None;
                        }
                    }
                }
                Some(Expr::Call(name, arguments))
            }
            Token::Op(_) => None,
        }
    }

    /// A location path, after `start` when the path continues an expression.
    fn location(&mut self, start: Option<Box<Expr>>) -> Option<Expr> {
        let mut steps = Vec::new();
        let mut absolute = false;
        if start.is_some() || matches!(self.peek(), Some(Token::Op(o)) if o == "/" || o == "//") {
            absolute = start.is_none();
            if self.eat_op("//") {
                steps.push(descendant_step());
            } else if self.eat_op("/") {
                let more = match self.peek() {
                    Some(Token::Name(_)) => true,
                    Some(Token::Op(o)) => matches!(o.as_str(), "@" | "." | ".." | "*"),
                    None | Some(_) => false,
                };
                if !more {
                    return Some(Expr::Path {
                        absolute,
                        start,
                        steps,
                    });
                }
            }
        }
        loop {
            steps.push(self.step()?);
            if self.eat_op("//") {
                steps.push(descendant_step());
            } else if !self.eat_op("/") {
                break;
            }
        }
        Some(Expr::Path {
            absolute,
            start,
            steps,
        })
    }

    fn step(&mut self) -> Option<Step> {
        if self.eat_op(".") {
            return Some(Step {
                axis: Axis::Itself,
                test: Test::Node,
                predicates: Vec::new(),
            });
        }
        if self.eat_op("..") {
            return Some(Step {
                axis: Axis::Parent,
                test: Test::Node,
                predicates: Vec::new(),
            });
        }
        let mut axis = Axis::Child;
        if self.eat_op("@") {
            axis = Axis::Attribute;
        } else if let Some(Token::Name(name)) = self.peek().cloned()
            && matches!(self.tokens.get(self.at + 1), Some(Token::Op(o)) if o == "::")
        {
            axis = match name.as_str() {
                "child" => Axis::Child,
                "descendant" => Axis::Descendant,
                "descendant-or-self" => Axis::DescendantOrSelf,
                "parent" => Axis::Parent,
                "ancestor" => Axis::Ancestor,
                "ancestor-or-self" => Axis::AncestorOrSelf,
                "following-sibling" => Axis::FollowingSibling,
                "preceding-sibling" => Axis::PrecedingSibling,
                "following" => Axis::Following,
                "preceding" => Axis::Preceding,
                "self" => Axis::Itself,
                "attribute" => Axis::Attribute,
                _ => return None,
            };
            self.at += 2;
        }
        let test = match self.tokens.get(self.at)?.clone() {
            Token::Op(o) if o == "*" => {
                self.at += 1;
                Test::Any
            }
            Token::Name(name) => {
                self.at += 1;
                if matches!(name.as_str(), "text" | "node" | "comment")
                    && matches!(self.peek(), Some(Token::Op(o)) if o == "(")
                {
                    self.at += 1;
                    if !self.eat_op(")") {
                        return None;
                    }
                    match name.as_str() {
                        "text" => Test::Text,
                        "node" => Test::Node,
                        _ => Test::Name(String::from("\u{0}comment")),
                    }
                } else {
                    Test::Name(name)
                }
            }
            _ => return None,
        };
        let mut predicates = Vec::new();
        while self.eat_op("[") {
            predicates.push(self.or()?);
            if !self.eat_op("]") {
                return None;
            }
        }
        Some(Step {
            axis,
            test,
            predicates,
        })
    }
}

fn descendant_step() -> Step {
    Step {
        axis: Axis::DescendantOrSelf,
        test: Test::Node,
        predicates: Vec::new(),
    }
}

/// The place of an item in the list a predicate or a function sees.
struct Context {
    node: NodeRef,
    position: usize,
    size: usize,
}

impl Expr {
    fn evaluate(&self, document: &Document) -> Answer {
        let root = NodeRef {
            index: 0,
            attribute: None,
        };
        eval(
            self,
            document,
            &Context {
                node: root,
                position: 1,
                size: 1,
            },
        )
    }
}

fn to_text(answer: &Answer, document: &Document) -> String {
    match answer {
        Answer::Nodes(nodes) => nodes
            .first()
            .map_or_else(String::new, |node| document.string_value(*node)),
        Answer::Number(n) => format_number(*n),
        Answer::Text(t) => t.clone(),
        Answer::Bool(flag) => flag.to_string(),
    }
}

fn format_number(n: f64) -> String {
    if n.is_nan() {
        "NaN".to_owned()
    } else if n.is_infinite() {
        if n > 0.0 { "Infinity" } else { "-Infinity" }.to_owned()
    } else if n.fract() == 0.0 && n.abs() < 1e15 {
        format!("{n:.0}")
    } else {
        format!("{n}")
    }
}

fn to_number(answer: &Answer, document: &Document) -> f64 {
    match answer {
        Answer::Number(n) => *n,
        Answer::Bool(flag) => f64::from(u8::from(*flag)),
        other => to_text(other, document)
            .trim()
            .parse::<f64>()
            .unwrap_or(f64::NAN),
    }
}

fn to_bool(answer: &Answer) -> bool {
    match answer {
        Answer::Nodes(nodes) => !nodes.is_empty(),
        Answer::Number(n) => *n != 0.0 && !n.is_nan(),
        Answer::Text(t) => !t.is_empty(),
        Answer::Bool(flag) => *flag,
    }
}

fn matches_test(document: &Document, node: NodeRef, test: &Test, attribute_axis: bool) -> bool {
    let kind = &document.nodes[node.index].kind;
    if let Some(attribute) = node.attribute {
        return match (test, kind) {
            (Test::Node | Test::Any, _) => true,
            (Test::Name(name), Kind::Element { attributes, .. }) => {
                attributes[attribute].0 == *name
            }
            _ => false,
        };
    }
    match (test, kind) {
        (Test::Node, _) | (Test::Text, Kind::Text(_)) => true,
        (Test::Any, Kind::Element { .. }) => !attribute_axis,
        (
            Test::Name(name),
            Kind::Element {
                name: found,
                namespace,
                ..
            },
        ) => found == name && (namespace.is_none() || name.contains(':')),
        _ => false,
    }
}

fn axis_nodes(document: &Document, node: NodeRef, axis: Axis) -> Vec<NodeRef> {
    let plain = |index: usize| NodeRef {
        index,
        attribute: None,
    };
    let siblings = |index: usize| {
        document.nodes[index]
            .parent
            .map(|parent| document.nodes[parent].children.clone())
            .unwrap_or_default()
    };
    let ancestors = |index: usize| {
        let mut out = Vec::new();
        let mut at = document.nodes[index].parent;
        while let Some(parent) = at {
            out.push(plain(parent));
            at = document.nodes[parent].parent;
        }
        out
    };
    if node.attribute.is_some() {
        return match axis {
            Axis::Parent => vec![plain(node.index)],
            Axis::Ancestor => {
                let mut out = vec![plain(node.index)];
                out.extend(ancestors(node.index));
                out
            }
            Axis::Itself | Axis::AncestorOrSelf | Axis::DescendantOrSelf => vec![node],
            _ => Vec::new(),
        };
    }
    let index = node.index;
    match axis {
        Axis::Child => document.nodes[index]
            .children
            .iter()
            .map(|c| plain(*c))
            .collect(),
        Axis::Descendant | Axis::DescendantOrSelf => {
            let mut all = Vec::new();
            if axis == Axis::DescendantOrSelf {
                all.push(index);
            }
            document.descendants(index, &mut all);
            all.into_iter().map(plain).collect()
        }
        Axis::Parent => document.nodes[index]
            .parent
            .map(plain)
            .into_iter()
            .collect(),
        Axis::Ancestor => ancestors(index),
        Axis::AncestorOrSelf => {
            let mut out = vec![node];
            out.extend(ancestors(index));
            out
        }
        Axis::Itself => vec![node],
        Axis::Attribute => match &document.nodes[index].kind {
            Kind::Element { attributes, .. } => (0..attributes.len())
                .map(|a| NodeRef {
                    index,
                    attribute: Some(a),
                })
                .collect(),
            _ => Vec::new(),
        },
        Axis::FollowingSibling => {
            let all = siblings(index);
            let at = all.iter().position(|c| *c == index).map_or(0, |p| p + 1);
            all[at..].iter().map(|c| plain(*c)).collect()
        }
        Axis::PrecedingSibling => {
            let all = siblings(index);
            let at = all.iter().position(|c| *c == index).unwrap_or(0);
            all[..at].iter().rev().map(|c| plain(*c)).collect()
        }
        Axis::Following => {
            let mut out = Vec::new();
            let mut current = index;
            while let Some(parent) = document.nodes[current].parent {
                let all = &document.nodes[parent].children;
                let at = all.iter().position(|c| *c == current).map_or(0, |p| p + 1);
                for sibling in &all[at..] {
                    out.push(*sibling);
                    document.descendants(*sibling, &mut out);
                }
                current = parent;
            }
            out.into_iter().map(plain).collect()
        }
        Axis::Preceding => {
            let ancestor_ids: Vec<usize> = ancestors(index).iter().map(|n| n.index).collect();
            (1..index)
                .filter(|i| !ancestor_ids.contains(i))
                .rev()
                .map(plain)
                .collect()
        }
    }
}

fn eval(expression: &Expr, document: &Document, context: &Context) -> Answer {
    match expression {
        Expr::Number(n) => Answer::Number(*n),
        Expr::Literal(l) => Answer::Text(l.clone()),
        Expr::Negate(inner) => {
            Answer::Number(-to_number(&eval(inner, document, context), document))
        }
        Expr::Union(left, right) => {
            let (Answer::Nodes(mut a), Answer::Nodes(b)) = (
                eval(left, document, context),
                eval(right, document, context),
            ) else {
                return Answer::Nodes(Vec::new());
            };
            a.extend(b);
            a.sort();
            a.dedup();
            Answer::Nodes(a)
        }
        Expr::Filter(base, predicates) => {
            let Answer::Nodes(nodes) = eval(base, document, context) else {
                return eval(base, document, context);
            };
            Answer::Nodes(filter(document, nodes, predicates))
        }
        Expr::Path {
            absolute,
            start,
            steps,
        } => {
            let mut current: Vec<NodeRef> = if let Some(start) = start {
                match eval(start, document, context) {
                    Answer::Nodes(nodes) => nodes,
                    other => return other,
                }
            } else if *absolute {
                vec![NodeRef {
                    index: 0,
                    attribute: None,
                }]
            } else {
                vec![context.node]
            };
            for step in steps {
                let mut next: Vec<NodeRef> = Vec::new();
                for node in &current {
                    let mut found: Vec<NodeRef> = axis_nodes(document, *node, step.axis)
                        .into_iter()
                        .filter(|n| {
                            matches_test(document, *n, &step.test, step.axis == Axis::Attribute)
                        })
                        .collect();
                    found = filter(document, found, &step.predicates);
                    next.extend(found);
                }
                next.sort();
                next.dedup();
                current = next;
            }
            Answer::Nodes(current)
        }
        Expr::Binary(op, left, right) => {
            let (a, b) = (
                eval(left, document, context),
                eval(right, document, context),
            );
            binary(op, &a, &b, document)
        }
        Expr::Call(name, arguments) => call(name, arguments, document, context),
    }
}

/// The nodes of a step that every predicate keeps; a number is a position.
fn filter(document: &Document, nodes: Vec<NodeRef>, predicates: &[Expr]) -> Vec<NodeRef> {
    let mut nodes = nodes;
    for predicate in predicates {
        let size = nodes.len();
        nodes = nodes
            .iter()
            .enumerate()
            .filter(|(at, node)| {
                let context = Context {
                    node: **node,
                    position: at + 1,
                    size,
                };
                match eval(predicate, document, &context) {
                    Answer::Number(n) => (n - count(at + 1)).abs() < f64::EPSILON,
                    other => to_bool(&other),
                }
            })
            .map(|(_, node)| *node)
            .collect();
    }
    nodes
}

fn count(n: usize) -> f64 {
    f64::from(u32::try_from(n).unwrap_or(u32::MAX))
}

fn binary(op: &str, a: &Answer, b: &Answer, document: &Document) -> Answer {
    match op {
        "or" => Answer::Bool(to_bool(a) || to_bool(b)),
        "and" => Answer::Bool(to_bool(a) && to_bool(b)),
        "+" | "-" | "*" | "div" | "mod" => {
            let (x, y) = (to_number(a, document), to_number(b, document));
            Answer::Number(match op {
                "+" => x + y,
                "-" => x - y,
                "*" => x * y,
                "div" => x / y,
                _ => x % y,
            })
        }
        _ => Answer::Bool(compare(op, a, b, document)),
    }
}

/// A comparison, true when it holds for some pair of the values the operands stand for.
fn compare(op: &str, a: &Answer, b: &Answer, document: &Document) -> bool {
    let strings = |answer: &Answer| -> Option<Vec<String>> {
        match answer {
            Answer::Nodes(nodes) => Some(nodes.iter().map(|n| document.string_value(*n)).collect()),
            _ => None,
        }
    };
    match (strings(a), strings(b)) {
        (Some(x), Some(y)) => x.iter().any(|p| {
            y.iter().any(|q| {
                compare_pair(
                    op,
                    &Answer::Text(p.clone()),
                    &Answer::Text(q.clone()),
                    document,
                )
            })
        }),
        (Some(x), None) => x
            .iter()
            .any(|p| compare_pair(op, &Answer::Text(p.clone()), b, document)),
        (None, Some(y)) => y
            .iter()
            .any(|q| compare_pair(op, a, &Answer::Text(q.clone()), document)),
        (None, None) => compare_pair(op, a, b, document),
    }
}

fn compare_pair(op: &str, a: &Answer, b: &Answer, document: &Document) -> bool {
    let equality = matches!(op, "=" | "!=");
    if equality && (matches!(a, Answer::Bool(_)) || matches!(b, Answer::Bool(_))) {
        let same = to_bool(a) == to_bool(b);
        return same == (op == "=");
    }
    if equality && matches!(a, Answer::Text(_)) && matches!(b, Answer::Text(_)) {
        let same = to_text(a, document) == to_text(b, document);
        return same == (op == "=");
    }
    let (x, y) = (to_number(a, document), to_number(b, document));
    match op {
        "=" => same(x, y),
        "!=" => !same(x, y),
        "<" => x < y,
        "<=" => x <= y,
        ">" => x > y,
        _ => x >= y,
    }
}

/// The call of a function of an expression, with the values of its arguments.
struct Call<'a> {
    arguments: &'a [Expr],
    document: &'a Document,
    context: &'a Context,
}

impl Call<'_> {
    fn value(&self, at: usize) -> Answer {
        eval(&self.arguments[at], self.document, self.context)
    }

    /// The text of argument `at`, or of the node in context when it is left out.
    fn text_arg(&self, at: usize) -> String {
        if at < self.arguments.len() {
            to_text(&self.value(at), self.document)
        } else {
            self.document.string_value(self.context.node)
        }
    }

    fn number_arg(&self, at: usize) -> f64 {
        to_number(&self.value(at), self.document)
    }

    /// The name of the first node of argument `at`, or of the node in context; the part after the
    /// prefix when `local`.
    fn node_name(&self, at: usize, local: bool) -> String {
        let node = if at < self.arguments.len() {
            match self.value(at) {
                Answer::Nodes(nodes) => nodes.first().copied(),
                _ => None,
            }
        } else {
            Some(self.context.node)
        };
        let full = node.map_or_else(String::new, |node| {
            match (&self.document.nodes[node.index].kind, node.attribute) {
                (Kind::Element { attributes, .. }, Some(attribute)) => {
                    attributes[attribute].0.clone()
                }
                (Kind::Element { name, .. }, None) => name.clone(),
                _ => String::new(),
            }
        });
        if local {
            full.rsplit(':').next().unwrap_or("").to_owned()
        } else {
            full
        }
    }

    /// The functions of nodes and positions.
    fn nodes(&self, name: &str) -> Option<Answer> {
        let context = self.context;
        Some(match (name, self.arguments.len()) {
            ("last", 0) => Answer::Number(count(context.size)),
            ("position", 0) => Answer::Number(count(context.position)),
            ("count", 1) => match self.value(0) {
                Answer::Nodes(nodes) => Answer::Number(count(nodes.len())),
                _ => Answer::Number(f64::NAN),
            },
            ("sum", 1) => match self.value(0) {
                Answer::Nodes(nodes) => Answer::Number(
                    nodes
                        .iter()
                        .map(|node| {
                            self.document
                                .string_value(*node)
                                .trim()
                                .parse::<f64>()
                                .unwrap_or(f64::NAN)
                        })
                        .sum(),
                ),
                _ => Answer::Number(f64::NAN),
            },
            ("id", 1) => {
                let wanted = match self.value(0) {
                    Answer::Nodes(nodes) => nodes
                        .iter()
                        .map(|node| self.document.string_value(*node))
                        .collect::<Vec<_>>()
                        .join(" "),
                    other => to_text(&other, self.document),
                };
                Answer::Nodes(self.document.elements_with_id(&wanted))
            }
            ("name", 0 | 1) => Answer::Text(self.node_name(0, false)),
            ("local-name", 0 | 1) => Answer::Text(self.node_name(0, true)),
            _ => return None,
        })
    }

    /// The functions of texts.
    fn texts(&self, name: &str) -> Option<Answer> {
        let arguments = self.arguments.len();
        Some(match (name, arguments) {
            ("string", 0 | 1) => Answer::Text(self.text_arg(0)),
            ("concat", 2..) => Answer::Text((0..arguments).map(|at| self.text_arg(at)).collect()),
            ("starts-with", 2) => Answer::Bool(self.text_arg(0).starts_with(&self.text_arg(1))),
            ("contains", 2) => Answer::Bool(self.text_arg(0).contains(&self.text_arg(1))),
            ("substring-before", 2) => {
                let (whole, part) = (self.text_arg(0), self.text_arg(1));
                Answer::Text(
                    whole
                        .find(&part)
                        .map_or_else(String::new, |at| whole[..at].to_owned()),
                )
            }
            ("substring-after", 2) => {
                let (whole, part) = (self.text_arg(0), self.text_arg(1));
                Answer::Text(
                    whole
                        .find(&part)
                        .map_or_else(String::new, |at| whole[at + part.len()..].to_owned()),
                )
            }
            ("substring", 2 | 3) => {
                let start = self.number_arg(1).round();
                let end = if arguments == 3 {
                    start + self.number_arg(2).round()
                } else {
                    f64::INFINITY
                };
                Answer::Text(
                    self.text_arg(0)
                        .chars()
                        .enumerate()
                        .filter(|(at, _)| {
                            let position = count(at + 1);
                            position >= start && position < end
                        })
                        .map(|(_, c)| c)
                        .collect(),
                )
            }
            ("string-length", 0 | 1) => Answer::Number(count(self.text_arg(0).chars().count())),
            ("normalize-space", 0 | 1) => Answer::Text(
                self.text_arg(0)
                    .split_whitespace()
                    .collect::<Vec<_>>()
                    .join(" "),
            ),
            ("translate", 3) => {
                let from: Vec<char> = self.text_arg(1).chars().collect();
                let to: Vec<char> = self.text_arg(2).chars().collect();
                Answer::Text(
                    self.text_arg(0)
                        .chars()
                        .filter_map(|c| match from.iter().position(|f| *f == c) {
                            Some(at) => to.get(at).copied(),
                            None => Some(c),
                        })
                        .collect(),
                )
            }
            _ => return None,
        })
    }

    /// The functions of booleans and numbers.
    fn numbers(&self, name: &str) -> Option<Answer> {
        Some(match (name, self.arguments.len()) {
            ("boolean", 1) => Answer::Bool(to_bool(&self.value(0))),
            ("not", 1) => Answer::Bool(!to_bool(&self.value(0))),
            ("lang", 1) => Answer::Bool(
                self.document
                    .is_language(self.context.node, &self.text_arg(0)),
            ),
            ("true", 0) => Answer::Bool(true),
            ("false", 0) => Answer::Bool(false),
            ("number", 0) => Answer::Number(to_number(
                &Answer::Text(self.document.string_value(self.context.node)),
                self.document,
            )),
            ("number", 1) => Answer::Number(self.number_arg(0)),
            ("floor", 1) => Answer::Number(self.number_arg(0).floor()),
            ("ceiling", 1) => Answer::Number(self.number_arg(0).ceil()),
            ("round", 1) => Answer::Number((self.number_arg(0) + 0.5).floor()),
            _ => return None,
        })
    }
}

fn call(name: &str, arguments: &[Expr], document: &Document, context: &Context) -> Answer {
    let call = Call {
        arguments,
        document,
        context,
    };
    call.nodes(name)
        .or_else(|| call.texts(name))
        .or_else(|| call.numbers(name))
        .unwrap_or(Answer::Number(f64::NAN))
}
