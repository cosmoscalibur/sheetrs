//! How a pattern of a criterion or a lookup is matched against a text, under the settings of the
//! document: wildcards, a regular expression or the text as it is, over the whole text or a part of
//! it. Letters never mind their case here; the case option of a document is for the operators of
//! comparison only.
//!
//! The oracle folds letters in two ways, and both are reproduced. A pattern with no wildcard
//! character (`*`, `?`, `~`) and every plain text pattern is compared letter by letter with the
//! criterion fold ([`criterion_key`]): `ς`, `σ` and `Σ` are one letter, `i`, `I` and `ı` are one,
//! and `ß`, `İ` and the Kelvin, Ohm and Angstrom signs stay what they are. A pattern with
//! wildcards, and every search, is matched over the search fold ([`search_fold`]), which spells
//! `ß` as `ss` and keeps `ı` and `İ`; there `?` stands for one letter of the spelled text and the
//! position a search reports is that of the character the match starts in.

use regex::{Regex, RegexBuilder};
use sheetrs_core::{SearchMode, Settings};

/// A text pattern ready to be matched against many texts.
#[derive(Debug, Clone)]
pub(crate) struct Matcher {
    kind: Kind,
}

#[derive(Debug, Clone)]
enum Kind {
    /// Wildcard characters in the pattern: the tokens match over the search fold.
    Wildcards { tokens: Tokens, whole: bool },
    /// A text without wildcard characters, or the text as it is: compared by the criterion fold,
    /// with its bytes in upper case when it is ASCII. `tokens` are those of a search for it.
    Plain {
        key: Vec<char>,
        ascii: Option<Vec<u8>>,
        tokens: Tokens,
        whole: bool,
    },
    /// The program and whether it has to match the whole text: a match of nothing is no match.
    Regex(Option<Regex>, bool),
}

/// The largest compiled program of a pattern: a pattern past it matches nothing.
const REGEX_LIMIT: usize = 1 << 22;

/// A piece of a wildcard pattern.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Tok {
    /// `?`: one letter.
    Any,
    /// `*`: any letters.
    Many,
    Literal(char),
}

/// The letters the criterion fold keeps as they are, whose upper case is another letter in the
/// oracle's reading: the Kelvin, Ohm and Angstrom signs, the capital theta symbol, two Coptic
/// letters and the dotted capital `İ`.
const KEPT: [char; 7] = [
    '\u{212A}', '\u{2126}', '\u{212B}', '\u{3F4}', '\u{2CEB}', '\u{2CEC}', '\u{130}',
];

/// The letters of `c` in the criterion fold: its upper case, with `ß` and `ẞ` one letter and the
/// letters of [`KEPT`] themselves.
fn criterion_key(c: char, out: &mut Vec<char>) {
    match c {
        'ß' | 'ẞ' => out.push('ß'),
        other if KEPT.contains(&other) => out.push(other),
        other => out.extend(other.to_uppercase()),
    }
}

/// The letters of `c` in the search fold: its lower case spelled out through its upper case (`ß`
/// is `ss`, final sigma is sigma, the Kelvin sign is `k`), with `ı` and `İ` themselves.
fn search_fold(c: char, out: &mut Vec<char>) {
    if c == 'İ' || c == 'ı' {
        out.push(c);
        return;
    }
    for lowered in c.to_lowercase() {
        for upper in lowered.to_uppercase() {
            out.extend(upper.to_lowercase());
        }
    }
}

/// `c` in the search fold when that is one letter, so that positions keep their meaning.
pub(crate) fn fold(c: char) -> char {
    let mut folded = Vec::with_capacity(3);
    search_fold(c, &mut folded);
    match folded.as_slice() {
        [single] => *single,
        _ => c,
    }
}

/// The text in the search fold and, for each letter of it, the index of the character it comes from.
fn fold_text(text: &str) -> (Vec<char>, Vec<usize>) {
    let mut folded = Vec::with_capacity(text.len());
    let mut origin = Vec::with_capacity(text.len());
    for (index, c) in text.chars().enumerate() {
        let before = folded.len();
        search_fold(c, &mut folded);
        origin.resize(origin.len() + folded.len() - before, index);
    }
    (folded, origin)
}

fn push_literal(tokens: &mut Vec<Tok>, c: char, fold_it: bool) {
    if fold_it {
        let mut folded = Vec::with_capacity(3);
        search_fold(c, &mut folded);
        tokens.extend(folded.into_iter().map(Tok::Literal));
    } else {
        tokens.push(Tok::Literal(c));
    }
}

/// The tokens of a wildcard pattern: `*` stands for any characters, `?` for one and `~` takes the
/// next character as it is. Letters are folded when `fold_it`.
fn tokenize(pattern: &str, fold_it: bool) -> Vec<Tok> {
    let mut tokens = Vec::new();
    let mut chars = pattern.chars();
    while let Some(c) = chars.next() {
        match c {
            '?' => tokens.push(Tok::Any),
            '*' => {
                if tokens.last() != Some(&Tok::Many) {
                    tokens.push(Tok::Many);
                }
            }
            '~' => push_literal(&mut tokens, chars.next().unwrap_or('~'), fold_it),
            other => push_literal(&mut tokens, other, fold_it),
        }
    }
    tokens
}

/// The tokens of a pattern with the letters folded as a search folds them.
pub(crate) fn wildcard(pattern: &str) -> Vec<Tok> {
    tokenize(pattern, false)
}

/// Whether `tokens` match, with the letters of `text` given by `at` over `len` positions. With
/// `end_free` the match may stop before the end of the text. When a letter does not match the
/// search backs up only to the last `*`, which takes one more letter, so the cost is at most the
/// product of both lengths.
fn run(tokens: &[Tok], len: usize, at: &impl Fn(usize) -> char, end_free: bool) -> bool {
    let (mut text, mut token) = (0, 0);
    let mut star: Option<(usize, usize)> = None;
    loop {
        if token == tokens.len() {
            if end_free || text == len {
                return true;
            }
        } else {
            match tokens[token] {
                Tok::Many => {
                    star = Some((token, text));
                    token += 1;
                    continue;
                }
                Tok::Any if text < len => {
                    token += 1;
                    text += 1;
                    continue;
                }
                Tok::Literal(c) if text < len && at(text) == c => {
                    token += 1;
                    text += 1;
                    continue;
                }
                _ => {}
            }
        }
        match star {
            Some((after, from)) if from < len => {
                star = Some((after, from + 1));
                token = after + 1;
                text = from + 1;
            }
            _ => return false,
        }
    }
}

/// The first position from `from`, before the end, where `tokens` match a prefix of the rest of
/// the text; one pass over the text from the end keeping a row of the tokens, so the cost is the
/// product of both lengths.
fn first_start(
    tokens: &[Tok],
    len: usize,
    at: &impl Fn(usize) -> char,
    from: usize,
) -> Option<usize> {
    let m = tokens.len();
    let mut next = vec![false; m + 1];
    let mut row = vec![false; m + 1];
    let mut found = None;
    for position in (from..=len).rev() {
        row[m] = true;
        for index in (0..m).rev() {
            row[index] = match tokens[index] {
                Tok::Many => row[index + 1] || (position < len && next[index]),
                Tok::Any => position < len && next[index + 1],
                Tok::Literal(c) => position < len && at(position) == c && next[index + 1],
            };
        }
        if position < len && row[0] {
            found = Some(position);
        }
        std::mem::swap(&mut row, &mut next);
    }
    found
}

/// Whether the tokens of `tokens` match a prefix of `rest`.
pub(crate) fn matches_at(tokens: &[Tok], rest: &[char]) -> bool {
    run(tokens, rest.len(), &|index| rest[index], true)
}

/// The tokens of a pattern, in the form to match the whole text and in the form to match a part.
#[derive(Debug, Clone)]
struct Tokens {
    exact: Vec<Tok>,
    open: Vec<Tok>,
}

impl Tokens {
    fn new(exact: Vec<Tok>) -> Self {
        let mut open = Vec::with_capacity(exact.len() + 1);
        if exact.first() != Some(&Tok::Many) {
            open.push(Tok::Many);
        }
        open.extend_from_slice(&exact);
        Self { exact, open }
    }

    /// The tokens of a wildcard pattern over the search fold.
    fn wildcards(pattern: &str) -> Self {
        Self::new(tokenize(pattern, true))
    }

    /// The tokens of a text as it is, over the search fold.
    fn literal(pattern: &str) -> Self {
        let mut tokens = Vec::new();
        for c in pattern.chars() {
            push_literal(&mut tokens, c, true);
        }
        Self::new(tokens)
    }

    fn matches(&self, text: &str, whole: bool) -> bool {
        let tokens = if whole { &self.exact } else { &self.open };
        if text.is_ascii() {
            let bytes = text.as_bytes();
            run(
                tokens,
                bytes.len(),
                &|index| char::from(bytes[index].to_ascii_lowercase()),
                !whole,
            )
        } else {
            let (folded, _) = fold_text(text);
            run(tokens, folded.len(), &|index| folded[index], !whole)
        }
    }

    /// The character of `text` the first match from the character `from` starts in.
    fn find(&self, text: &str, from: usize) -> Option<usize> {
        if text.is_ascii() {
            let bytes = text.as_bytes();
            first_start(
                &self.exact,
                bytes.len(),
                &|index| char::from(bytes[index].to_ascii_lowercase()),
                from,
            )
        } else {
            let (folded, origin) = fold_text(text);
            let start = origin.partition_point(|index| *index < from);
            first_start(&self.exact, folded.len(), &|index| folded[index], start)
                .map(|found| origin[found])
        }
    }
}

/// Whether the wildcard `pattern` matches the whole `text` over the search fold.
pub(crate) fn wildcard_whole(pattern: &str, text: &str) -> bool {
    Tokens::wildcards(pattern).matches(text, true)
}

fn criterion_key_of(text: &str) -> Vec<char> {
    let mut key = Vec::with_capacity(text.len());
    for c in text.chars() {
        criterion_key(c, &mut key);
    }
    key
}

/// Whether `text` equals `key` in the criterion fold, or holds it when it is not `whole`.
fn plain_matches(key: &[char], ascii: Option<&[u8]>, text: &str, whole: bool) -> bool {
    if let (Some(wanted), true) = (ascii, text.is_ascii()) {
        let bytes = text.as_bytes();
        let same = |window: &[u8]| {
            window
                .iter()
                .zip(wanted)
                .all(|(byte, wanted)| byte.to_ascii_uppercase() == *wanted)
        };
        return if whole {
            bytes.len() == wanted.len() && same(bytes)
        } else {
            wanted.is_empty() || bytes.windows(wanted.len()).any(same)
        };
    }
    let found = criterion_key_of(text);
    if whole {
        found == key
    } else {
        key.is_empty() || found.windows(key.len()).any(|window| window == key)
    }
}

impl Matcher {
    /// The matcher of `pattern`; `whole` is whether it has to match the whole text.
    pub(crate) fn new(settings: &Settings, pattern: &str, whole: bool) -> Self {
        let kind = match settings.search {
            SearchMode::Wildcards if pattern.contains(['*', '?', '~']) => Kind::Wildcards {
                tokens: Tokens::wildcards(pattern),
                whole,
            },
            SearchMode::Wildcards | SearchMode::Literal => Kind::Plain {
                key: criterion_key_of(pattern),
                ascii: pattern
                    .is_ascii()
                    .then(|| pattern.to_ascii_uppercase().into_bytes()),
                tokens: Tokens::literal(pattern),
                whole,
            },
            SearchMode::Regex => {
                let anchored = if whole {
                    format!("^(?:{pattern})$")
                } else {
                    pattern.to_owned()
                };
                Kind::Regex(
                    RegexBuilder::new(&anchored)
                        .case_insensitive(true)
                        .size_limit(REGEX_LIMIT)
                        .build()
                        .ok(),
                    whole,
                )
            }
        };
        Self { kind }
    }

    /// The matcher of a criterion or a lookup, which follows the whole-cell setting.
    pub(crate) fn for_cells(settings: &Settings, pattern: &str) -> Self {
        Self::new(settings, pattern, settings.whole_cell)
    }

    /// Whether `text` matches.
    pub(crate) fn is_match(&self, text: &str) -> bool {
        match &self.kind {
            Kind::Wildcards { tokens, whole } => tokens.matches(text, *whole),
            Kind::Plain {
                key, ascii, whole, ..
            } => plain_matches(key, ascii.as_deref(), text, *whole),
            Kind::Regex(regex, true) => regex.as_ref().is_some_and(|regex| regex.is_match(text)),
            Kind::Regex(regex, false) => regex
                .as_ref()
                .is_some_and(|regex| regex.find_iter(text).any(|found| !found.is_empty())),
        }
    }

    /// The character position of the first match in `text` from the character `from`, for a
    /// search: the pattern as wildcards, as a regular expression or as plain text, whatever the
    /// whole-cell setting says; `None` when nothing matches. A match that is empty is not one.
    pub(crate) fn find_from(&self, text: &str, from: usize) -> Option<usize> {
        let offset = text
            .char_indices()
            .nth(from)
            .map_or(text.len(), |(at, _)| at);
        match &self.kind {
            Kind::Regex(regex, _) => {
                let found = regex
                    .as_ref()?
                    .find_at(text, offset)
                    .filter(|found| !found.is_empty())
                    .map(|found| found.start())?;
                Some(text[..found].chars().count())
            }
            Kind::Wildcards { tokens, .. } | Kind::Plain { tokens, .. } => tokens.find(text, from),
        }
    }
}
